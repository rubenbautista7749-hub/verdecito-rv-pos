from collections import Counter
import csv
import ctypes
from datetime import datetime, timedelta
from email.mime.text import MIMEText
import io
import math
import os
import random
import smtplib
import ssl
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Inches, Pt, RGBColor
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
from matplotlib.figure import Figure
from PIL import Image, ImageDraw, ImageTk

from reportes_ejecutivos import generar_reporte_excel_completo, generar_reporte_word_completo
from database import (
    BACKUPS_DIR,
    BASE_DIR,
    BaseDatos,
    EXPORT_DIR,
    TICKETS_DIR,
    formatear_fecha_ui,
)


def activar_dpi_windows():
    if os.name == "nt":
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            try:
                ctypes.windll.user32.SetProcessDPIAware()
            except Exception:
                pass


activar_dpi_windows()

SMTP_GMAIL_REMITENTE_DEFAULT = ""
SMTP_GMAIL_APP_PASSWORD_DEFAULT = ""

BG_OSCURO = "#090D16"
BG_PANEL = "#101726"
BG_TARJETA = "#172136"
BG_INPUT = "#0D1320"
BORDE_TECH = "#223252"
BORDE_ACTIVO = "#00F5D4"
CIAN_NEON = "#00F5D4"
AZUL_NEON = "#00BBF9"
AMBAR_TECH = "#FFB703"
VIOLETA_TECH = "#9B5DE5"
ROJO_NEON = "#FF4D6D"
VERDE_COCA = "#22C55E"
VERDE_CLARO = "#4ADE80"
TEXTO_BLANCO = "#F1F5F9"
TEXTO_GRIS = "#8FA1BF"


def estilizar_tabla_word(tabla, color_cabecera="101726"):
    """Aplica bordes limpios y cabecera oscura elegante a una tabla de Word (.docx)."""
    tabla.alignment = WD_TABLE_ALIGNMENT.CENTER
    for idx_fila, fila in enumerate(tabla.rows):
        for celda in fila.cells:
            tcPr = celda._tc.get_or_add_tcPr()
            borders = parse_xml(
                f'<w:tcBorders {nsdecls("w")}>'
                '<w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
                '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
                '<w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
                '<w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
                "</w:tcBorders>"
            )
            tcPr.append(borders)
            if idx_fila == 0:
                shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_cabecera}"/>')
                tcPr.append(shading)
                for p in celda.paragraphs:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    for run in p.runs:
                        run.bold = True
                        run.font.color.rgb = RGBColor(255, 255, 255)
                        run.font.size = Pt(9.5)
            else:
                if idx_fila % 2 == 0:
                    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F8FAFC"/>')
                    tcPr.append(shading)
                for p in celda.paragraphs:
                    for run in p.runs:
                        run.font.size = Pt(9)


class PanelDesplegable(tk.Frame):
    def __init__(self, parent, bg=BG_OSCURO):
        super().__init__(parent, bg=bg)
        self.canvas = tk.Canvas(self, bg=bg, highlightthickness=0)
        self.scrollbar = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        self.inner = tk.Frame(self.canvas, bg=bg)

        self.inner.bind(
            "<Configure>",
            lambda e: self.canvas.configure(scrollregion=self.canvas.bbox("all")),
        )
        self.window_id = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.canvas.configure(yscrollcommand=self.scrollbar.set)
        self.canvas.bind("<Configure>", self._ajustar_ancho_interno)
        self.canvas.bind("<Enter>", self._vincular_rueda)
        self.canvas.bind("<Leave>", self._desvincular_rueda)

        self.canvas.pack(side="left", fill="both", expand=True)
        self.scrollbar.pack(side="right", fill="y")

    def _ajustar_ancho_interno(self, event):
        self.canvas.itemconfig(self.window_id, width=event.width)

    def _vincular_rueda(self, _event):
        self.canvas.bind_all("<MouseWheel>", self._on_mousewheel)

    def _desvincular_rueda(self, _event):
        self.canvas.unbind_all("<MouseWheel>")

    def _on_mousewheel(self, event):
        if self.canvas.winfo_exists():
            self.canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")


class LicoreriaApp:
    def __init__(self, root):
        self.root = root
        self.root.title("VERDECITO RV • Licorería & Hoja de Coca")
        self.root.minsize(1024, 620)
        self.root.configure(bg=BG_OSCURO)
        self.configurar_ventana_pantalla()

        try:
            self.db = BaseDatos()
        except Exception as err:
            messagebox.showerror(
                "Error de Conexión a SQL Server",
                f"No se pudo conectar a SQL Server.\nRevisa config.py.\n\nDetalle:\n{err}",
            )
            raise

        self.carrito = []
        self.usuario_actual = None
        self.codigo_en_edicion = None
        self.cliente_id_en_edicion = None
        self.qr_id_en_edicion = None
        self.ruta_imagen_form = ""
        self.ruta_imagen_qr_form = ""
        self.ruta_foto_perfil_temp = ""
        self.mapa_qrs_pos = {}
        self.mapa_clientes_pos = {}
        self.mostrar_clave_login = False

        self._img_ref_pos = None
        self._img_ref_inv = None
        self._img_ref_qr_form = None
        self._img_ref_qr_tabla = None
        self._img_ref_qr_modal = None
        self._img_ref_header_avatar = None
        self._img_ref_perfil = None

        self.codigos_recuperacion = {}

        self.configurar_estilos()
        self.mostrar_login()

    def configurar_ventana_pantalla(self):
        try:
            self.root.state("zoomed")
        except Exception:
            ancho = self.root.winfo_screenwidth()
            alto = max(650, self.root.winfo_screenheight() - 60)
            self.root.geometry(f"{ancho}x{alto}+0+0")

    def configurar_estilos(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure(
            "Treeview",
            background=BG_TARJETA,
            foreground=TEXTO_BLANCO,
            fieldbackground=BG_TARJETA,
            rowheight=28,
            font=("Segoe UI", 10),
            borderwidth=1,
            relief="flat",
        )
        style.configure(
            "Treeview.Heading",
            background=BG_INPUT,
            foreground=CIAN_NEON,
            font=("Consolas", 10, "bold"),
            relief="flat",
            padding=[6, 6],
        )
        style.map(
            "Treeview",
            background=[("selected", "#1E3A5F")],
            foreground=[("selected", CIAN_NEON)],
        )
        style.configure("TNotebook", background=BG_OSCURO, borderwidth=0)
        style.configure(
            "TNotebook.Tab",
            background=BG_PANEL,
            foreground=TEXTO_GRIS,
            padding=[11, 9],
            font=("Segoe UI", 9, "bold"),
        )
        style.map(
            "TNotebook.Tab",
            background=[("selected", BG_TARJETA)],
            foreground=[("selected", VERDE_CLARO)],
        )
        style.configure(
            "TCombobox",
            fieldbackground=BG_INPUT,
            background=BG_TARJETA,
            foreground=TEXTO_BLANCO,
            arrowcolor=CIAN_NEON,
            bordercolor=BORDE_TECH,
        )

    def crear_tarjeta_tech(self, parent, acento=BORDE_TECH, padx=16, pady=14):
        marco = tk.Frame(parent, bg=BG_PANEL, highlightbackground=acento, highlightthickness=1)
        cuerpo = tk.Frame(marco, bg=BG_PANEL, padx=padx, pady=pady)
        cuerpo.pack(fill="both", expand=True)
        marco.cuerpo = cuerpo
        return marco

    def crear_input_tech(self, parent, show=None, width=None, justify="left", font_size=10):
        kw = dict(
            bg=BG_INPUT,
            fg=TEXTO_BLANCO,
            insertbackground=CIAN_NEON,
            relief="flat",
            highlightbackground=BORDE_TECH,
            highlightcolor=BORDE_ACTIVO,
            highlightthickness=1,
            font=("Segoe UI", font_size),
            justify=justify,
        )
        if show:
            kw["show"] = show
        if width:
            kw["width"] = width
        return tk.Entry(parent, **kw)

    def crear_boton_tech(
        self, parent, texto, bg, fg, command, padx=14, pady=7, font_size=9, fill=None, side=None, expand=False
    ):
        btn = tk.Button(
            parent,
            text=texto,
            font=("Segoe UI", font_size, "bold"),
            bg=bg,
            fg=fg,
            activebackground=BG_TARJETA,
            activeforeground=CIAN_NEON,
            relief="flat",
            bd=0,
            cursor="hand2",
            padx=padx,
            pady=pady,
            command=command,
        )
        pack_kw = {}
        if fill:
            pack_kw["fill"] = fill
        if side:
            pack_kw["side"] = side
        if expand:
            pack_kw["expand"] = expand
        if pack_kw:
            btn.pack(**pack_kw)
        return btn

    def limpiar_ventana(self):
        for widget in self.root.winfo_children():
            widget.destroy()

    def cargar_photo_image(self, ruta_relativa, size=(160, 160)):
        if not ruta_relativa:
            return None
        ruta_completa = (
            ruta_relativa if os.path.isabs(ruta_relativa) else os.path.join(BASE_DIR, ruta_relativa)
        )
        if not os.path.exists(ruta_completa):
            return None
        try:
            img = Image.open(ruta_completa).convert("RGBA")
            img.thumbnail(size, Image.Resampling.LANCZOS)
            return ImageTk.PhotoImage(img)
        except Exception:
            return None

    def cargar_avatar_circular(self, ruta_relativa, size=34):
        if not ruta_relativa:
            return None
        ruta_completa = (
            ruta_relativa if os.path.isabs(ruta_relativa) else os.path.join(BASE_DIR, ruta_relativa)
        )
        if not os.path.exists(ruta_completa):
            return None
        try:
            img = Image.open(ruta_completa).convert("RGBA")
            lado = min(img.size)
            izq = (img.width - lado) // 2
            sup = (img.height - lado) // 2
            img = img.crop((izq, sup, izq + lado, sup + lado)).resize((size, size), Image.Resampling.LANCZOS)

            mascara = Image.new("L", (size, size), 0)
            draw = ImageDraw.Draw(mascara)
            draw.ellipse((0, 0, size - 1, size - 1), fill=255)
            avatar = Image.new("RGBA", (size, size), (0, 0, 0, 0))
            avatar.paste(img, (0, 0), mask=mascara)
            return ImageTk.PhotoImage(avatar)
        except Exception:
            return None

    def _bloq_mayus_activo(self):
        if os.name == "nt":
            try:
                return bool(ctypes.windll.user32.GetKeyState(0x14) & 1)
            except Exception:
                return False
        return False

    # ==================== PANTALLA DE LOGIN ====================
    def mostrar_login(self):
        self.limpiar_ventana()
        self.root.title("VERDECITO RV • Tradición, Sabor y Calidad")
        self.mostrar_clave_login = False
        contenedor = tk.Frame(self.root, bg=BG_OSCURO)
        contenedor.pack(expand=True)

        tarjeta = tk.Frame(
            contenedor,
            bg=BG_PANEL,
            padx=48,
            pady=32,
            highlightbackground=VERDE_COCA,
            highlightthickness=1,
        )
        tarjeta.pack()

        # --- BANNER ILUSTRADO: HOJAS DE COCA Y BOTELLITAS DE LICOR ---
        canvas_logo = tk.Canvas(tarjeta, width=360, height=74, bg=BG_PANEL, highlightthickness=0)
        canvas_logo.pack(pady=(0, 4))

        # Botellita izquierda
        canvas_logo.create_rectangle(36, 14, 46, 22, fill="#38BDF8", outline="")
        canvas_logo.create_rectangle(37, 22, 45, 32, fill="#0284C7", outline="#7DD3FC", width=1)
        canvas_logo.create_polygon(
            37, 32, 45, 32, 52, 40, 52, 66, 30, 66, 30, 40, fill="#0F2942", outline="#38BDF8", width=1.5
        )
        canvas_logo.create_rectangle(33, 45, 49, 57, fill="#00F5B8", outline="")

        # Ramillete de 3 hojas de coca (Izquierda)
        canvas_logo.create_oval(62, 34, 78, 60, fill="#16A34A", outline=VERDE_CLARO, width=1.2)
        canvas_logo.create_oval(74, 24, 92, 56, fill=VERDE_COCA, outline="#86EFAC", width=1.5)
        canvas_logo.create_line(83, 27, 83, 54, fill="#DCFCE7", width=1.2)
        canvas_logo.create_oval(88, 36, 103, 60, fill="#15803D", outline=VERDE_CLARO, width=1.2)

        # Emblema central con hoja de coca brillante
        canvas_logo.create_oval(158, 10, 202, 64, fill="#064E3B", outline="#00F5B8", width=2)
        canvas_logo.create_polygon(180, 16, 193, 38, 180, 58, 167, 38, fill=VERDE_COCA, outline="#A7F3D0", width=1.5)
        canvas_logo.create_line(180, 18, 180, 56, fill="#ECFDF5", width=1.5)

        # Ramillete de 3 hojas de coca (Derecha)
        canvas_logo.create_oval(257, 36, 272, 60, fill="#15803D", outline=VERDE_CLARO, width=1.2)
        canvas_logo.create_oval(268, 24, 286, 56, fill=VERDE_COCA, outline="#86EFAC", width=1.5)
        canvas_logo.create_line(277, 27, 277, 54, fill="#DCFCE7", width=1.2)
        canvas_logo.create_oval(282, 34, 298, 60, fill="#16A34A", outline=VERDE_CLARO, width=1.2)

        # Botellita derecha
        canvas_logo.create_rectangle(314, 14, 324, 22, fill="#FBBF24", outline="")
        canvas_logo.create_rectangle(315, 22, 323, 32, fill="#D97706", outline="#FDE68A", width=1)
        canvas_logo.create_polygon(
            315, 32, 323, 32, 330, 40, 330, 66, 308, 66, 308, 40, fill="#291D0A", outline="#FBBF24", width=1.5
        )
        canvas_logo.create_rectangle(311, 45, 327, 57, fill=VERDE_COCA, outline="")

        # --- TÍTULO Y FRASE BONITA ---
        tk.Label(
            tarjeta,
            text="🌿  VERDECITO RV  🍾",
            font=("Consolas", 20, "bold"),
            bg=BG_PANEL,
            fg=VERDE_CLARO,
        ).pack(pady=(2, 2))

        tk.Label(
            tarjeta,
            text="“El sabor de nuestra tierra y el mejor encuentro en cada brindis”",
            font=("Segoe UI", 9, "italic"),
            bg=BG_PANEL,
            fg="#A7F3D0",
        ).pack(pady=(0, 20))

        tk.Label(tarjeta, text="CORREO ELECTRÓNICO", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS).pack(
            anchor="w"
        )
        self.entry_user = self.crear_input_tech(tarjeta, width=38, font_size=11)
        self.entry_user.pack(pady=(5, 14), ipady=7)
        self.entry_user.focus_set()

        fila_lbl_pass = tk.Frame(tarjeta, bg=BG_PANEL)
        fila_lbl_pass.pack(fill="x")
        tk.Label(
            fila_lbl_pass,
            text="CONTRASEÑA (DISTINGUE MAYÚSCULAS)",
            font=("Consolas", 9, "bold"),
            bg=BG_PANEL,
            fg=TEXTO_GRIS,
        ).pack(side="left")
        self.btn_ojito_login = tk.Button(
            fila_lbl_pass,
            text="👁 Mostrar",
            font=("Segoe UI", 8, "bold"),
            bg=BG_PANEL,
            fg=CIAN_NEON,
            bd=0,
            cursor="hand2",
            command=self.alternar_ver_clave_login,
        )
        self.btn_ojito_login.pack(side="right")

        self.entry_pass = self.crear_input_tech(tarjeta, show="•", width=38, font_size=11)
        self.entry_pass.pack(pady=(5, 6), ipady=7)
        self.entry_pass.bind("<Return>", lambda e: self.validar_login())
        self.entry_pass.bind("<KeyRelease>", self.verificar_tecla_mayusculas)

        self.lbl_aviso_mayus = tk.Label(
            tarjeta,
            text="",
            font=("Consolas", 8, "bold"),
            bg=BG_PANEL,
            fg=AMBAR_TECH,
        )
        self.lbl_aviso_mayus.pack(anchor="w", pady=(0, 14))
        self.verificar_tecla_mayusculas()

        self.crear_boton_tech(
            tarjeta,
            "🌿  INGRESAR A VERDECITO RV",
            bg=VERDE_COCA,
            fg=BG_OSCURO,
            command=self.validar_login,
            padx=20,
            pady=10,
            font_size=10,
            fill="x",
        )

        link_recuperar = tk.Button(
            tarjeta,
            text="¿Olvidaste tu contraseña? Recuperar por Gmail",
            font=("Segoe UI", 9, "underline"),
            bg=BG_PANEL,
            fg=AZUL_NEON,
            activebackground=BG_PANEL,
            activeforeground=CIAN_NEON,
            bd=0,
            cursor="hand2",
            command=self.abrir_ventana_recuperacion_gmail,
        )
        link_recuperar.pack(pady=(16, 0))

    def alternar_ver_clave_login(self):
        self.mostrar_clave_login = not self.mostrar_clave_login
        if self.mostrar_clave_login:
            self.entry_pass.config(show="")
            self.btn_ojito_login.config(text="🙈 Ocultar")
        else:
            self.entry_pass.config(show="•")
            self.btn_ojito_login.config(text="👁 Mostrar")

    def verificar_tecla_mayusculas(self, _event=None):
        if hasattr(self, "lbl_aviso_mayus"):
            if self._bloq_mayus_activo():
                self.lbl_aviso_mayus.config(text="⚠ BLOQ MAYÚS ACTIVADO EN TU TECLADO")
            else:
                self.lbl_aviso_mayus.config(text="")

    # ==================== RECUPERACIÓN POR GMAIL ====================
    def enviar_codigo_smtp_gmail(self, correo_destino, codigo_6_digitos):
        remitente = self.db.obtener_config("smtp_gmail_user", SMTP_GMAIL_REMITENTE_DEFAULT).strip()
        app_pass = self.db.obtener_config("smtp_gmail_pass", SMTP_GMAIL_APP_PASSWORD_DEFAULT).strip()

        if not remitente or not app_pass:
            raise RuntimeError(
                "El servidor de correo Gmail aún no está configurado.\n"
                "El DUEÑO debe ingresar su correo Gmail y 'Contraseña de aplicación' "
                "en la pestaña '👤 MI PERFIL'."
            )

        cuerpo_html = f"""
        <html>
        <body style="font-family: Arial, sans-serif; background-color: #090D16; color: #F1F5F9; padding: 24px;">
            <div style="max-width: 480px; margin: auto; background: #101726; border: 1px solid #22C55E; border-radius: 8px; padding: 24px;">
                <h2 style="color: #4ADE80; margin-top: 0;">🌿 VERDECITO RV • Recuperación de Acceso</h2>
                <p>Tu código de verificación para <b>{correo_destino}</b> es:</p>
                <div style="background: #0D1320; border: 1px dashed #00BBF9; padding: 14px; text-align: center; font-size: 28px; font-weight: bold; letter-spacing: 6px; color: #FFB703;">
                    {codigo_6_digitos}
                </div>
            </div>
        </body>
        </html>
        """
        msg = MIMEText(cuerpo_html, "html", "utf-8")
        msg["Subject"] = f"Código de recuperación VERDECITO RV: {codigo_6_digitos}"
        msg["From"] = f"VERDECITO RV Soporte <{remitente}>"
        msg["To"] = correo_destino

        contexto = ssl.create_default_context()
        with smtplib.SMTP_SSL("smtp.gmail.com", 465, context=contexto, timeout=15) as server:
            server.login(remitente, app_pass)
            server.sendmail(remitente, [correo_destino], msg.as_string())

    def abrir_ventana_recuperacion_gmail(self):
        modal = tk.Toplevel(self.root)
        modal.title("Recuperar Contraseña vía Gmail")
        modal.geometry("460x435")
        modal.resizable(False, False)
        modal.configure(bg=BG_PANEL)
        modal.transient(self.root)
        modal.grab_set()

        marco = tk.Frame(modal, bg=BG_PANEL, padx=28, pady=22)
        marco.pack(fill="both", expand=True)

        tk.Label(marco, text="// RECUPERACIÓN POR GMAIL", font=("Consolas", 13, "bold"), bg=BG_PANEL, fg=CIAN_NEON).pack(
            anchor="w", pady=(0, 6)
        )
        tk.Label(marco, text="TU CORREO GMAIL:", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS).pack(
            anchor="w"
        )
        ent_correo = self.crear_input_tech(marco, font_size=10)
        ent_correo.pack(fill="x", pady=(4, 10), ipady=5)

        lbl_estado = tk.Label(marco, text="", font=("Segoe UI", 9), bg=BG_PANEL, fg=AMBAR_TECH, wraplength=390)

        def accion_enviar_codigo():
            correo = ent_correo.get().strip()
            if not correo:
                messagebox.showwarning("Correo requerido", "Escribe tu correo electrónico.", parent=modal)
                return
            usuario = self.db.obtener_usuario_por_correo(correo)
            if not usuario:
                messagebox.showerror("No encontrado", "No existe ninguna cuenta con ese correo.", parent=modal)
                return

            codigo = f"{random.randint(100000, 999999)}"
            btn_enviar.config(state="disabled", text="⏳ ENVIANDO...")
            lbl_estado.config(text="Conectando con Gmail...", fg=AZUL_NEON)

            def tarea_envio():
                try:
                    self.enviar_codigo_smtp_gmail(usuario["correo"], codigo)
                except Exception as err:
                    if modal.winfo_exists():
                        self.root.after(0, lambda e=str(err): al_fallar_envio(e))
                    return
                if modal.winfo_exists():
                    self.root.after(0, lambda: al_completar_envio(usuario["correo"], codigo))

            def al_fallar_envio(err_texto):
                if not modal.winfo_exists():
                    return
                btn_enviar.config(state="normal", text="📧 ENVIAR CÓDIGO A MI GMAIL")
                messagebox.showerror("Error al enviar correo", err_texto, parent=modal)

            def al_completar_envio(correo_ok, cod_ok):
                if not modal.winfo_exists():
                    return
                self.codigos_recuperacion[correo_ok.lower()] = {
                    "codigo": cod_ok,
                    "expira": datetime.now() + timedelta(minutes=10),
                }
                btn_enviar.config(state="normal", text="📧 ENVIAR CÓDIGO A MI GMAIL")
                lbl_estado.config(text=f"✓ Código enviado a {correo_ok}.", fg=CIAN_NEON)

            threading.Thread(target=tarea_envio, daemon=True).start()

        btn_enviar = self.crear_boton_tech(
            marco,
            "📧 ENVIAR CÓDIGO A MI GMAIL",
            bg=AZUL_NEON,
            fg=BG_OSCURO,
            command=accion_enviar_codigo,
            padx=12,
            pady=7,
            font_size=9,
            fill="x",
        )
        lbl_estado.pack(anchor="w", pady=(6, 10))

        tk.Label(marco, text="CÓDIGO RECIBIDO (6 DÍGITOS):", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS).pack(
            anchor="w"
        )
        ent_codigo = self.crear_input_tech(marco, font_size=11, justify="center")
        ent_codigo.pack(fill="x", pady=(4, 10), ipady=5)

        tk.Label(
            marco,
            text="NUEVA CONTRASEÑA (RESPETA MAYÚSCULAS):",
            font=("Consolas", 9, "bold"),
            bg=BG_PANEL,
            fg=TEXTO_GRIS,
        ).pack(anchor="w")
        ent_nueva_pass = self.crear_input_tech(marco, font_size=10)
        ent_nueva_pass.pack(fill="x", pady=(4, 14), ipady=5)

        def accion_restablecer():
            correo = ent_correo.get().strip().lower()
            codigo_ingresado = ent_codigo.get().strip()
            nueva_clave = ent_nueva_pass.get().strip()

            registro = self.codigos_recuperacion.get(correo)
            if not registro or datetime.now() > registro["expira"] or codigo_ingresado != registro["codigo"]:
                messagebox.showerror("Error", "Código inválido o expirado.", parent=modal)
                return
            if len(nueva_clave) < 4:
                messagebox.showwarning("Clave muy corta", "Mínimo 4 caracteres.", parent=modal)
                return

            self.db.actualizar_password_por_correo(correo, nueva_clave)
            del self.codigos_recuperacion[correo]
            messagebox.showinfo("Contraseña Actualizada", "Contraseña cambiada con éxito.", parent=modal)
            modal.destroy()

        self.crear_boton_tech(
            marco,
            "🔐 VERIFICAR Y CAMBIAR CONTRASEÑA",
            bg=CIAN_NEON,
            fg=BG_OSCURO,
            command=accion_restablecer,
            padx=12,
            pady=8,
            font_size=9,
            fill="x",
        )

    def validar_login(self):
        correo = self.entry_user.get().strip()
        clave = self.entry_pass.get().strip()
        usuario, error_msg = self.db.validar_usuario(correo, clave)
        if usuario:
            self.usuario_actual = usuario
            self.carrito.clear()
            self.codigo_en_edicion = None
            self.cliente_id_en_edicion = None
            self.qr_id_en_edicion = None
            self.ruta_imagen_form = ""
            self.ruta_imagen_qr_form = ""
            self.ruta_foto_perfil_temp = usuario.get("foto", "")
            self.construir_interfaz_principal()
            if usuario["rol"] == "DUEÑO":
                self.verificar_alerta_stock_bajo()
        else:
            messagebox.showerror("Acceso Denegado", error_msg)

    def verificar_alerta_stock_bajo(self):
        bajos = [p for p in self.db.obtener_productos() if p["stock"] <= 5]
        if bajos:
            detalle = "\n".join(f"• {p['nombre']} (Stock: {p['stock']} und)" for p in bajos)
            messagebox.showwarning(
                "Alerta de Stock Bajo (≤ 5 unidades)",
                f"Los siguientes productos requieren reposición:\n\n{detalle}",
            )

    # ==================== INTERFAZ PRINCIPAL ====================
    def construir_interfaz_principal(self):
        self.limpiar_ventana()

        header = tk.Frame(
            self.root,
            bg=BG_PANEL,
            height=60,
            padx=20,
            highlightbackground=VERDE_COCA,
            highlightthickness=1,
        )
        header.pack(fill="x")

        tk.Label(header, text="🌿 VERDECITO RV 🍾", font=("Consolas", 15, "bold"), bg=BG_PANEL, fg=VERDE_CLARO).pack(
            side="left", pady=12
        )
        tk.Label(
            header,
            text="  |  Licorería & Hoja de Coca • El mejor encuentro en cada brindis",
            font=("Segoe UI", 10, "italic"),
            bg=BG_PANEL,
            fg="#A7F3D0",
        ).pack(side="left", pady=12)

        rol = self.usuario_actual["rol"]
        color_rol = VERDE_CLARO if rol == "DUEÑO" else AZUL_NEON

        self.crear_boton_tech(
            header,
            "⏻ SALIR",
            bg=ROJO_NEON,
            fg=TEXTO_BLANCO,
            command=self.mostrar_login,
            padx=12,
            pady=5,
            font_size=9,
            side="right",
        )

        badge_user = tk.Frame(
            header, bg=BG_TARJETA, padx=10, pady=4, highlightbackground=color_rol, highlightthickness=1
        )
        badge_user.pack(side="right", padx=14, pady=8)

        self.lbl_header_avatar = tk.Label(badge_user, bg=BG_TARJETA)
        self.lbl_header_avatar.pack(side="left", padx=(0, 8))

        self.lbl_header_usuario = tk.Label(
            badge_user, text="", font=("Consolas", 9, "bold"), bg=BG_TARJETA, fg=color_rol
        )
        self.lbl_header_usuario.pack(side="left")
        self.refrescar_badge_usuario()

        self.notebook = ttk.Notebook(self.root)
        self.notebook.pack(fill="both", expand=True, padx=10, pady=(8, 10))

        scroll_ventas = PanelDesplegable(self.notebook, bg=BG_OSCURO)
        self.notebook.add(scroll_ventas, text="🛒 CATÁLOGO & POS")
        self.construir_tab_ventas(scroll_ventas.inner)

        scroll_clientes = PanelDesplegable(self.notebook, bg=BG_OSCURO)
        self.notebook.add(scroll_clientes, text="🤝 CLIENTES")
        self.construir_tab_clientes(scroll_clientes.inner)

        scroll_inventario = PanelDesplegable(self.notebook, bg=BG_OSCURO)
        self.notebook.add(scroll_inventario, text="📦 INVENTARIO")

        scroll_qr = PanelDesplegable(self.notebook, bg=BG_OSCURO)
        self.notebook.add(scroll_qr, text="📱 PAGOS QR")

        scroll_reportes = PanelDesplegable(self.notebook, bg=BG_OSCURO)
        self.notebook.add(scroll_reportes, text="📊 CAJA & REPORTES")

        scroll_estadistica = PanelDesplegable(self.notebook, bg=BG_OSCURO)
        self.notebook.add(scroll_estadistica, text="📈 ESTADÍSTICA")

        scroll_admin = PanelDesplegable(self.notebook, bg=BG_OSCURO)
        self.notebook.add(scroll_admin, text="👥 USUARIOS & BACKUP")

        scroll_perfil = PanelDesplegable(self.notebook, bg=BG_OSCURO)
        self.notebook.add(scroll_perfil, text="👤 MI PERFIL")

        if rol == "DUEÑO":
            self.construir_tab_inventario(scroll_inventario.inner)
            self.construir_tab_qr_dueno(scroll_qr.inner)
            self.construir_tab_reportes(scroll_reportes.inner)
            self.construir_tab_estadistica(scroll_estadistica.inner)
            self.construir_tab_admin_usuarios(scroll_admin.inner)
        else:
            self.construir_pantalla_bloqueada(scroll_inventario.inner, "Gestión de Inventario, Costos y Mermas")
            self.construir_pantalla_bloqueada(scroll_qr.inner, "Configuración de Códigos QR de Cobro")
            self.construir_pantalla_bloqueada(scroll_reportes.inner, "Arqueo de Caja, Ganancias y Anulaciones")
            self.construir_pantalla_bloqueada(scroll_estadistica.inner, "Estadística Financiera y Probabilidad")
            self.construir_pantalla_bloqueada(scroll_admin.inner, "Gestión de Cajeros y Copias de Seguridad")

        self.construir_tab_perfil(scroll_perfil.inner)

    def refrescar_badge_usuario(self):
        if not hasattr(self, "lbl_header_usuario"):
            return
        rol = self.usuario_actual["rol"]
        self.lbl_header_usuario.config(text=f"{self.usuario_actual['nombre']} [{rol}]")
        avatar = self.cargar_avatar_circular(self.usuario_actual.get("foto", ""), size=30)
        if avatar:
            self._img_ref_header_avatar = avatar
            self.lbl_header_avatar.config(image=avatar, text="")
        else:
            self._img_ref_header_avatar = None
            self.lbl_header_avatar.config(image="", text="●", fg=VERDE_CLARO, font=("Consolas", 10, "bold"))

    # ==================== PESTAÑA: CLIENTES (ACCESIBLE PARA CAJERO Y DUEÑO) ====================
    def construir_tab_clientes(self, parent):
        contenedor = tk.Frame(parent, bg=BG_OSCURO)
        contenedor.pack(fill="both", expand=True)

        card_form = self.crear_tarjeta_tech(contenedor, acento=CIAN_NEON, padx=18, pady=14)
        card_form.pack(side="left", fill="y", padx=(0, 10))
        card_form.configure(width=390)
        form = card_form.cuerpo

        self.lbl_titulo_cliente = tk.Label(
            form, text="// REGISTRAR NUEVO CLIENTE", font=("Consolas", 11, "bold"), bg=BG_PANEL, fg=CIAN_NEON
        )
        self.lbl_titulo_cliente.pack(anchor="w", pady=(0, 8))

        tk.Label(
            form,
            text="Escribe nombres y apellidos tal como deseas (respeta mayúsculas y minúsculas).",
            font=("Segoe UI", 9),
            bg=BG_PANEL,
            fg=TEXTO_GRIS,
            wraplength=345,
            justify="left",
        ).pack(anchor="w", pady=(0, 12))

        tk.Label(form, text="CI / NIT DEL CLIENTE:", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS).pack(
            anchor="w"
        )
        self.ent_cli_ci = self.crear_input_tech(form, font_size=10)
        self.ent_cli_ci.pack(fill="x", pady=(3, 10), ipady=5)

        tk.Label(
            form, text="NOMBRE COMPLETO / RAZÓN SOCIAL:", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS
        ).pack(anchor="w")
        self.ent_cli_nombre = self.crear_input_tech(form, font_size=10)
        self.ent_cli_nombre.pack(fill="x", pady=(3, 10), ipady=5)

        tk.Label(form, text="TELÉFONO / CELULAR:", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS).pack(
            anchor="w"
        )
        self.ent_cli_tel = self.crear_input_tech(form, font_size=10)
        self.ent_cli_tel.pack(fill="x", pady=(3, 10), ipady=5)

        tk.Label(form, text="CORREO ELECTRÓNICO (OPCIONAL):", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS).pack(
            anchor="w"
        )
        self.ent_cli_correo = self.crear_input_tech(form, font_size=10)
        self.ent_cli_correo.pack(fill="x", pady=(3, 14), ipady=5)

        fila_btns = tk.Frame(form, bg=BG_PANEL)
        fila_btns.pack(fill="x")
        btn_g = self.crear_boton_tech(
            fila_btns,
            "💾 GUARDAR CLIENTE",
            bg=CIAN_NEON,
            fg=BG_OSCURO,
            command=self.guardar_cliente_crud,
            padx=12,
            pady=8,
            font_size=9,
            side="left",
            fill="x",
            expand=True,
        )
        btn_g.pack_configure(padx=(0, 6))

        self.crear_boton_tech(
            fila_btns,
            "Limpiar",
            bg=BG_TARJETA,
            fg=TEXTO_BLANCO,
            command=self.limpiar_formulario_cliente,
            padx=10,
            pady=8,
            font_size=9,
            side="right",
        )

        card_der = self.crear_tarjeta_tech(contenedor, acento=BORDE_TECH, padx=16, pady=14)
        card_der.pack(side="right", fill="both", expand=True)
        der = card_der.cuerpo

        cabecera_der = tk.Frame(der, bg=BG_PANEL)
        cabecera_der.pack(fill="x", pady=(0, 8))
        tk.Label(
            cabecera_der,
            text="// CARTERA DE CLIENTES REGISTRADOS",
            font=("Consolas", 11, "bold"),
            bg=BG_PANEL,
            fg=CIAN_NEON,
        ).pack(side="left")

        self.crear_boton_tech(
            cabecera_der,
            "🗑️ Eliminar",
            bg=ROJO_NEON,
            fg=TEXTO_BLANCO,
            command=self.eliminar_cliente_seleccionado,
            padx=10,
            pady=5,
            font_size=9,
            side="right",
        )
        btn_ed = self.crear_boton_tech(
            cabecera_der,
            "✏️ Editar",
            bg=AMBAR_TECH,
            fg=BG_OSCURO,
            command=self.cargar_cliente_para_editar,
            padx=10,
            pady=5,
            font_size=9,
            side="right",
        )
        btn_ed.pack_configure(padx=(0, 6))

        fila_busq = tk.Frame(der, bg=BG_PANEL)
        fila_busq.pack(fill="x", pady=(0, 10))
        tk.Label(fila_busq, text="BUSCAR CLIENTE:", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS).pack(
            side="left"
        )
        self.ent_buscar_cliente = self.crear_input_tech(fila_busq, font_size=10)
        self.ent_buscar_cliente.pack(side="left", fill="x", expand=True, padx=8, ipady=4)
        self.ent_buscar_cliente.bind("<KeyRelease>", lambda e: self.actualizar_tabla_clientes())

        cols = ("id", "ci_nit", "nombre", "telefono", "correo")
        self.tree_clientes = ttk.Treeview(der, columns=cols, show="headings", height=14)
        for c, t in zip(cols, ["ID", "CI / NIT", "NOMBRE COMPLETO", "TELÉFONO", "CORREO"]):
            self.tree_clientes.heading(c, text=t)
        self.tree_clientes.column("id", width=50, anchor="center")
        self.tree_clientes.column("ci_nit", width=120, anchor="center")
        self.tree_clientes.column("nombre", width=260)
        self.tree_clientes.column("telefono", width=120, anchor="center")
        self.tree_clientes.column("correo", width=200)
        self.tree_clientes.pack(fill="both", expand=True)
        self.tree_clientes.bind("<Double-1>", lambda e: self.cargar_cliente_para_editar())

        self.actualizar_tabla_clientes()

    def limpiar_formulario_cliente(self):
        self.cliente_id_en_edicion = None
        self.lbl_titulo_cliente.config(text="// REGISTRAR NUEVO CLIENTE")
        self.ent_cli_ci.delete(0, tk.END)
        self.ent_cli_nombre.delete(0, tk.END)
        self.ent_cli_tel.delete(0, tk.END)
        self.ent_cli_correo.delete(0, tk.END)

    def cargar_cliente_para_editar(self):
        sel = self.tree_clientes.selection()
        if not sel:
            messagebox.showwarning("Selecciona", "Selecciona un cliente de la tabla para editar.")
            return
        vals = self.tree_clientes.item(sel[0], "values")
        cid = int(vals[0])
        if cid == 1:
            messagebox.showinfo("Cliente del sistema", "El 'Cliente General (Mostrador)' no se edita.")
            return
        self.cliente_id_en_edicion = cid
        self.lbl_titulo_cliente.config(text=f"// EDITANDO CLIENTE #{cid}")
        self.ent_cli_ci.delete(0, tk.END)
        self.ent_cli_ci.insert(0, vals[1])
        self.ent_cli_nombre.delete(0, tk.END)
        self.ent_cli_nombre.insert(0, vals[2])
        self.ent_cli_tel.delete(0, tk.END)
        self.ent_cli_tel.insert(0, vals[3] if vals[3] != "—" else "")
        self.ent_cli_correo.delete(0, tk.END)
        self.ent_cli_correo.insert(0, vals[4] if vals[4] != "—" else "")

    def guardar_cliente_crud(self):
        ci_nit = self.ent_cli_ci.get().strip()
        nombre = self.ent_cli_nombre.get().strip()
        telefono = self.ent_cli_tel.get().strip()
        correo = self.ent_cli_correo.get().strip()

        if not ci_nit or not nombre:
            messagebox.showwarning("Campos obligatorios", "Ingresa al menos CI/NIT y Nombre completo.")
            return

        try:
            if self.cliente_id_en_edicion:
                self.db.actualizar_cliente(self.cliente_id_en_edicion, ci_nit, nombre, telefono, correo)
                messagebox.showinfo("Cliente Actualizado", f"Datos de '{nombre}' actualizados.")
            else:
                self.db.registrar_cliente(ci_nit, nombre, telefono, correo)
                messagebox.showinfo("Cliente Registrado", f"Cliente '{nombre}' guardado correctamente.")
        except Exception as err:
            messagebox.showerror("Error al guardar cliente", f"Verifica que el CI/NIT no esté duplicado:\n{err}")
            return

        self.limpiar_formulario_cliente()
        self.actualizar_tabla_clientes()
        self.refrescar_selector_clientes_pos()

    def eliminar_cliente_seleccionado(self):
        sel = self.tree_clientes.selection()
        if not sel:
            messagebox.showwarning("Selecciona", "Selecciona un cliente de la tabla para eliminar.")
            return
        vals = self.tree_clientes.item(sel[0], "values")
        cid = int(vals[0])
        if not messagebox.askyesno("Eliminar Cliente", f"¿Eliminar al cliente '{vals[2]}'?"):
            return
        try:
            self.db.eliminar_cliente(cid)
        except Exception as err:
            messagebox.showerror("No se puede eliminar", str(err))
            return
        self.limpiar_formulario_cliente()
        self.actualizar_tabla_clientes()
        self.refrescar_selector_clientes_pos()

    def actualizar_tabla_clientes(self):
        if not hasattr(self, "tree_clientes"):
            return
        for item in self.tree_clientes.get_children():
            self.tree_clientes.delete(item)
        busq = self.ent_buscar_cliente.get().strip() if hasattr(self, "ent_buscar_cliente") else ""
        for c in self.db.obtener_clientes(busqueda=busq):
            self.tree_clientes.insert(
                "",
                "end",
                values=(c["id"], c["ci_nit"], c["nombre"], c["telefono"] or "—", c["correo"] or "—"),
            )

    def abrir_registro_rapido_cliente_pos(self):
        modal = tk.Toplevel(self.root)
        modal.title("Registrar Cliente Rápido")
        modal.geometry("400x330")
        modal.resizable(False, False)
        modal.configure(bg=BG_PANEL)
        modal.transient(self.root)
        modal.grab_set()

        marco = tk.Frame(modal, bg=BG_PANEL, padx=22, pady=18)
        marco.pack(fill="both", expand=True)

        tk.Label(marco, text="// NUEVO CLIENTE RÁPIDO", font=("Consolas", 11, "bold"), bg=BG_PANEL, fg=CIAN_NEON).pack(
            anchor="w", pady=(0, 10)
        )
        tk.Label(marco, text="CI / NIT:", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS).pack(anchor="w")
        e_ci = self.crear_input_tech(marco, font_size=10)
        e_ci.pack(fill="x", pady=(3, 8), ipady=4)
        e_ci.focus_set()

        tk.Label(marco, text="NOMBRE COMPLETO:", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS).pack(
            anchor="w"
        )
        e_nom = self.crear_input_tech(marco, font_size=10)
        e_nom.pack(fill="x", pady=(3, 8), ipady=4)

        tk.Label(marco, text="TELÉFONO:", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS).pack(anchor="w")
        e_tel = self.crear_input_tech(marco, font_size=10)
        e_tel.pack(fill="x", pady=(3, 14), ipady=4)

        def guardar_y_seleccionar():
            ci = e_ci.get().strip()
            nom = e_nom.get().strip()
            tel = e_tel.get().strip()
            if not ci or not nom:
                messagebox.showwarning("Faltan datos", "Ingresa CI/NIT y Nombre.", parent=modal)
                return
            try:
                nuevo_id = self.db.registrar_cliente(ci, nom, tel, "")
            except Exception as err:
                messagebox.showerror("Error", f"No se pudo registrar (¿CI duplicado?):\n{err}", parent=modal)
                return
            self.actualizar_tabla_clientes()
            self.refrescar_selector_clientes_pos(seleccionar_id=nuevo_id)
            modal.destroy()

        self.crear_boton_tech(
            marco,
            "✅ GUARDAR Y SELECCIONAR",
            bg=CIAN_NEON,
            fg=BG_OSCURO,
            command=guardar_y_seleccionar,
            padx=12,
            pady=8,
            font_size=9,
            fill="x",
        )

    def refrescar_selector_clientes_pos(self, seleccionar_id=None):
        if not hasattr(self, "combo_cliente_pos"):
            return
        clientes = self.db.obtener_clientes()
        self.mapa_clientes_pos = {}
        opciones = []
        idx_seleccion = 0
        for idx, c in enumerate(clientes):
            etiqueta = f"{c['nombre']} [CI/NIT: {c['ci_nit']}]"
            self.mapa_clientes_pos[etiqueta] = c
            opciones.append(etiqueta)
            if seleccionar_id and c["id"] == seleccionar_id:
                idx_seleccion = idx
        if opciones:
            self.combo_cliente_pos["values"] = opciones
            self.combo_cliente_pos.current(idx_seleccion)

    # ==================== PESTAÑA: GESTIÓN DE USUARIOS Y BACKUP ====================
    def construir_tab_admin_usuarios(self, parent):
        contenedor = tk.Frame(parent, bg=BG_OSCURO)
        contenedor.pack(fill="both", expand=True)

        card_izq = self.crear_tarjeta_tech(contenedor, acento=CIAN_NEON, padx=18, pady=14)
        card_izq.pack(side="left", fill="y", padx=(0, 10))
        card_izq.configure(width=395)
        izq = card_izq.cuerpo

        tk.Label(izq, text="// CREAR CUENTA DE PERSONAL", font=("Consolas", 11, "bold"), bg=BG_PANEL, fg=CIAN_NEON).pack(
            anchor="w", pady=(0, 10)
        )

        tk.Label(izq, text="NOMBRE COMPLETO:", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS).pack(anchor="w")
        self.ent_new_user_nombre = self.crear_input_tech(izq, font_size=10)
        self.ent_new_user_nombre.pack(fill="x", pady=(3, 8), ipady=4)

        tk.Label(izq, text="CORREO / GMAIL:", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS).pack(anchor="w")
        self.ent_new_user_correo = self.crear_input_tech(izq, font_size=10)
        self.ent_new_user_correo.pack(fill="x", pady=(3, 8), ipady=4)

        tk.Label(izq, text="TELÉFONO:", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS).pack(anchor="w")
        self.ent_new_user_tel = self.crear_input_tech(izq, font_size=10)
        self.ent_new_user_tel.pack(fill="x", pady=(3, 8), ipady=4)

        tk.Label(
            izq, text="CONTRASEÑA INICIAL (RESPETA MAYÚSCULAS):", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS
        ).pack(anchor="w")
        self.ent_new_user_pass = self.crear_input_tech(izq, font_size=10)
        self.ent_new_user_pass.pack(fill="x", pady=(3, 8), ipady=4)

        tk.Label(izq, text="ROL EN EL SISTEMA:", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS).pack(anchor="w")
        self.combo_new_user_rol = ttk.Combobox(
            izq, values=["TRABAJADOR", "DUEÑO"], state="readonly", font=("Segoe UI", 10)
        )
        self.combo_new_user_rol.current(0)
        self.combo_new_user_rol.pack(fill="x", pady=(3, 12))

        self.crear_boton_tech(
            izq,
            "➕ CREAR USUARIO",
            bg=CIAN_NEON,
            fg=BG_OSCURO,
            command=self.crear_nuevo_usuario_admin,
            padx=12,
            pady=8,
            font_size=9,
            fill="x",
        )

        tk.Frame(izq, bg=BORDE_TECH, height=1).pack(fill="x", pady=14)
        tk.Label(
            izq, text="// RESPALDO DE IMÁGENES (.ZIP)", font=("Consolas", 10, "bold"), bg=BG_PANEL, fg=AMBAR_TECH
        ).pack(anchor="w", pady=(0, 6))

        btn_bkp = self.crear_boton_tech(
            izq,
            "💾 DESCARGAR BACKUP IMÁGENES (.ZIP)",
            bg=AMBAR_TECH,
            fg=BG_OSCURO,
            command=self.generar_backup_zip,
            padx=12,
            pady=8,
            font_size=9,
            fill="x",
        )
        btn_bkp.pack_configure(pady=(0, 8))

        self.crear_boton_tech(
            izq,
            "♻️ RESTAURAR IMÁGENES (.ZIP)",
            bg=AZUL_NEON,
            fg=BG_OSCURO,
            command=self.restaurar_backup_zip_ui,
            padx=12,
            pady=8,
            font_size=9,
            fill="x",
        )

        card_der = self.crear_tarjeta_tech(contenedor, acento=BORDE_TECH, padx=16, pady=14)
        card_der.pack(side="right", fill="both", expand=True)
        der = card_der.cuerpo

        cabecera_der = tk.Frame(der, bg=BG_PANEL)
        cabecera_der.pack(fill="x", pady=(0, 10))
        tk.Label(
            cabecera_der,
            text="// PERSONAL Y ACCESOS REGISTRADOS",
            font=("Consolas", 11, "bold"),
            bg=BG_PANEL,
            fg=CIAN_NEON,
        ).pack(side="left")

        self.crear_boton_tech(
            cabecera_der,
            "🔑 Resetear Clave",
            bg=AZUL_NEON,
            fg=BG_OSCURO,
            command=self.resetear_clave_usuario_seleccionado,
            padx=10,
            pady=5,
            font_size=9,
            side="right",
        )
        btn_toggle = self.crear_boton_tech(
            cabecera_der,
            "⏯ Activar / Suspender",
            bg=AMBAR_TECH,
            fg=BG_OSCURO,
            command=self.alternar_estado_usuario_seleccionado,
            padx=10,
            pady=5,
            font_size=9,
            side="right",
        )
        btn_toggle.pack_configure(padx=(0, 8))

        cols = ("id", "nombre", "correo", "telefono", "rol", "estado")
        self.tree_usuarios_admin = ttk.Treeview(der, columns=cols, show="headings", height=14)
        for col, tit in zip(cols, ["ID", "NOMBRE", "CORREO", "TELÉFONO", "ROL", "ESTADO"]):
            self.tree_usuarios_admin.heading(col, text=tit)
        self.tree_usuarios_admin.column("id", width=45, anchor="center")
        self.tree_usuarios_admin.column("nombre", width=180)
        self.tree_usuarios_admin.column("correo", width=210)
        self.tree_usuarios_admin.column("telefono", width=110, anchor="center")
        self.tree_usuarios_admin.column("rol", width=105, anchor="center")
        self.tree_usuarios_admin.column("estado", width=95, anchor="center")
        self.tree_usuarios_admin.tag_configure("suspendido", foreground=ROJO_NEON)
        self.tree_usuarios_admin.pack(fill="both", expand=True)

        self.actualizar_tabla_usuarios_admin()

    def actualizar_tabla_usuarios_admin(self):
        if not hasattr(self, "tree_usuarios_admin"):
            return
        for item in self.tree_usuarios_admin.get_children():
            self.tree_usuarios_admin.delete(item)
        for u in self.db.obtener_todos_usuarios():
            estado = "ACTIVO" if u["activo"] else "SUSPENDIDO"
            tags = () if u["activo"] else ("suspendido",)
            self.tree_usuarios_admin.insert(
                "",
                "end",
                values=(u["id"], u["nombre"], u["correo"], u["telefono"] or "—", u["rol"], estado),
                tags=tags,
            )

    def crear_nuevo_usuario_admin(self):
        nombre = self.ent_new_user_nombre.get().strip()
        correo = self.ent_new_user_correo.get().strip()
        telefono = self.ent_new_user_tel.get().strip()
        clave = self.ent_new_user_pass.get().strip()
        rol = self.combo_new_user_rol.get()

        if not nombre or not correo or not clave:
            messagebox.showwarning("Campos obligatorios", "Completa nombre, correo y contraseña inicial.")
            return
        if "@" not in correo:
            messagebox.showwarning("Correo inválido", "Ingresa un correo válido.")
            return
        if len(clave) < 4:
            messagebox.showwarning("Contraseña corta", "La contraseña debe tener al menos 4 caracteres.")
            return

        try:
            self.db.crear_usuario(nombre, correo, telefono, clave, rol=rol, activo=1)
        except Exception:
            messagebox.showerror("Correo duplicado", "Ya existe una cuenta con ese correo electrónico.")
            return

        self.ent_new_user_nombre.delete(0, tk.END)
        self.ent_new_user_correo.delete(0, tk.END)
        self.ent_new_user_tel.delete(0, tk.END)
        self.ent_new_user_pass.delete(0, tk.END)
        self.actualizar_tabla_usuarios_admin()
        messagebox.showinfo("Usuario Creado", f"La cuenta para {nombre} ({rol}) fue creada.")

    def alternar_estado_usuario_seleccionado(self):
        sel = self.tree_usuarios_admin.selection()
        if not sel:
            return
        vals = self.tree_usuarios_admin.item(sel[0], "values")
        user_id = int(vals[0])
        if user_id == self.usuario_actual["id"]:
            messagebox.showwarning("Acción no permitida", "No puedes suspender tu propia cuenta activa.")
            return
        nuevo_estado = 0 if vals[5] == "ACTIVO" else 1
        self.db.cambiar_estado_usuario(user_id, nuevo_estado)
        self.actualizar_tabla_usuarios_admin()

    def resetear_clave_usuario_seleccionado(self):
        sel = self.tree_usuarios_admin.selection()
        if not sel:
            return
        vals = self.tree_usuarios_admin.item(sel[0], "values")
        user_id = int(vals[0])
        nueva_clave = simpledialog.askstring(
            "Resetear Contraseña",
            f"Ingresa la nueva contraseña para {vals[1]} (respeta mayúsculas):",
            parent=self.root,
        )
        if not nueva_clave or len(nueva_clave.strip()) < 4:
            return
        self.db.cambiar_password_usuario_id(user_id, nueva_clave.strip())
        messagebox.showinfo("Clave Actualizada", f"Se actualizó la contraseña de {vals[1]}.")

    def generar_backup_zip(self):
        sello = datetime.now().strftime("%Y%m%d_%H%M%S")
        ruta = filedialog.asksaveasfilename(
            title="Guardar Copia de Imágenes (.ZIP)",
            initialdir=BACKUPS_DIR,
            initialfile=f"backup_imagenes_{sello}.zip",
            defaultextension=".zip",
            filetypes=[("Archivo ZIP", "*.zip")],
        )
        if not ruta:
            return
        self.db.crear_respaldo_zip(ruta)
        messagebox.showinfo("Backup Completado", f"Respaldo creado:\n{ruta}")

    def restaurar_backup_zip_ui(self):
        ruta = filedialog.askopenfilename(
            title="Seleccionar archivo de Backup (.ZIP)",
            initialdir=BACKUPS_DIR,
            filetypes=[("Archivo ZIP", "*.zip")],
        )
        if not ruta:
            return
        self.db.restaurar_respaldo_zip(ruta)
        messagebox.showinfo("Restauración Exitosa", "Imágenes restauradas.")

    # ==================== PESTAÑA: PAGOS QR (DUEÑO) ====================
    def construir_tab_qr_dueno(self, parent):
        contenedor = tk.Frame(parent, bg=BG_OSCURO)
        contenedor.pack(fill="both", expand=True)

        card_form = self.crear_tarjeta_tech(contenedor, acento=CIAN_NEON, padx=18, pady=14)
        card_form.pack(side="left", fill="y", padx=(0, 10))
        card_form.configure(width=400)
        form = card_form.cuerpo

        self.lbl_titulo_qr_form = tk.Label(
            form, text="// AGREGAR CÓDIGO QR DE COBRO", font=("Consolas", 11, "bold"), bg=BG_PANEL, fg=CIAN_NEON
        )
        self.lbl_titulo_qr_form.pack(anchor="w", pady=(0, 8))

        tk.Label(form, text="NOMBRE / ALIAS DEL QR:", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS).pack(
            anchor="w"
        )
        self.ent_qr_titulo = self.crear_input_tech(form, font_size=10)
        self.ent_qr_titulo.pack(fill="x", pady=(3, 10), ipady=5)

        tk.Label(form, text="BANCO O BILLETERA:", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS).pack(
            anchor="w"
        )
        self.ent_qr_banco = self.crear_input_tech(form, font_size=10)
        self.ent_qr_banco.pack(fill="x", pady=(3, 10), ipady=5)

        tk.Label(form, text="NOMBRE DEL TITULAR:", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS).pack(
            anchor="w"
        )
        self.ent_qr_titular = self.crear_input_tech(form, font_size=10)
        self.ent_qr_titular.pack(fill="x", pady=(3, 10), ipady=5)

        self.var_qr_activo = tk.IntVar(value=1)
        tk.Checkbutton(
            form,
            text="QR Activo (Disponible en caja)",
            variable=self.var_qr_activo,
            bg=BG_PANEL,
            fg=CIAN_NEON,
            selectcolor=BG_INPUT,
            activebackground=BG_PANEL,
            activeforeground=CIAN_NEON,
            font=("Segoe UI", 9, "bold"),
        ).pack(anchor="w", pady=(0, 10))

        fila_img_qr = tk.Frame(form, bg=BG_PANEL)
        fila_img_qr.pack(fill="x", pady=(2, 12))

        self.crear_boton_tech(
            fila_img_qr,
            "📲 Subir Imagen QR",
            bg=AZUL_NEON,
            fg=BG_OSCURO,
            command=self.seleccionar_imagen_qr,
            padx=12,
            pady=7,
            font_size=9,
            side="left",
        )
        self.lbl_img_qr_form = tk.Label(
            fila_img_qr,
            text="Sin imagen\nQR",
            font=("Segoe UI", 8),
            bg=BG_TARJETA,
            fg=TEXTO_GRIS,
            width=125,
            height=125,
            compound="center",
        )
        self.lbl_img_qr_form.pack(side="right")

        fila_btns = tk.Frame(form, bg=BG_PANEL)
        fila_btns.pack(fill="x", pady=(4, 0))
        btn_g_qr = self.crear_boton_tech(
            fila_btns,
            "💾 GUARDAR QR",
            bg=CIAN_NEON,
            fg=BG_OSCURO,
            command=self.guardar_qr_crud,
            padx=12,
            pady=8,
            font_size=9,
            side="left",
            fill="x",
            expand=True,
        )
        btn_g_qr.pack_configure(padx=(0, 6))
        self.crear_boton_tech(
            fila_btns,
            "Limpiar",
            bg=BG_TARJETA,
            fg=TEXTO_BLANCO,
            command=self.limpiar_formulario_qr,
            padx=10,
            pady=8,
            font_size=9,
            side="right",
        )

        card_der = self.crear_tarjeta_tech(contenedor, acento=BORDE_TECH, padx=16, pady=14)
        card_der.pack(side="right", fill="both", expand=True)
        der = card_der.cuerpo

        cabecera_der = tk.Frame(der, bg=BG_PANEL)
        cabecera_der.pack(fill="x", pady=(0, 10))
        tk.Label(
            cabecera_der, text="// CÓDIGOS QR REGISTRADOS", font=("Consolas", 11, "bold"), bg=BG_PANEL, fg=CIAN_NEON
        ).pack(side="left")

        self.crear_boton_tech(
            cabecera_der,
            "🗑️ Eliminar QR",
            bg=ROJO_NEON,
            fg=TEXTO_BLANCO,
            command=self.eliminar_qr_seleccionado,
            padx=10,
            pady=5,
            font_size=9,
            side="right",
        )
        btn_edit_qr = self.crear_boton_tech(
            cabecera_der,
            "✏️ Modificar QR",
            bg=AMBAR_TECH,
            fg=BG_OSCURO,
            command=self.cargar_qr_para_editar,
            padx=10,
            pady=5,
            font_size=9,
            side="right",
        )
        btn_edit_qr.pack_configure(padx=(0, 6))

        zona_lista = tk.Frame(der, bg=BG_PANEL)
        zona_lista.pack(fill="both", expand=True)

        cols = ("id", "titulo", "banco", "titular", "estado")
        self.tree_qrs = ttk.Treeview(zona_lista, columns=cols, show="headings", height=12)
        for c, t in zip(cols, ["ID", "ALIAS QR", "BANCO / BILLETERA", "TITULAR", "ESTADO"]):
            self.tree_qrs.heading(c, text=t)
        self.tree_qrs.column("id", width=50, anchor="center")
        self.tree_qrs.column("titulo", width=180)
        self.tree_qrs.column("banco", width=160, anchor="center")
        self.tree_qrs.column("titular", width=190)
        self.tree_qrs.column("estado", width=95, anchor="center")
        self.tree_qrs.pack(side="left", fill="both", expand=True)
        self.tree_qrs.bind("<<TreeviewSelect>>", self.al_seleccionar_qr_tabla)

        panel_prev_qr = tk.Frame(
            zona_lista,
            bg=BG_INPUT,
            width=230,
            padx=12,
            pady=12,
            highlightbackground=AZUL_NEON,
            highlightthickness=1,
        )
        panel_prev_qr.pack(side="right", fill="y", padx=(10, 0))
        panel_prev_qr.pack_propagate(False)

        tk.Label(panel_prev_qr, text="[ VISTA PREVIA QR ]", font=("Consolas", 9, "bold"), bg=BG_INPUT, fg=AZUL_NEON).pack(
            pady=(0, 8)
        )
        self.lbl_preview_qr_tabla = tk.Label(
            panel_prev_qr,
            text="Selecciona un QR",
            font=("Segoe UI", 9),
            bg=BG_TARJETA,
            fg=TEXTO_GRIS,
            width=195,
            height=195,
            compound="center",
        )
        self.lbl_preview_qr_tabla.pack()
        self.lbl_info_qr_tabla = tk.Label(
            panel_prev_qr, text="", font=("Segoe UI", 9, "bold"), bg=BG_INPUT, fg=TEXTO_BLANCO, wraplength=200
        )
        self.lbl_info_qr_tabla.pack(pady=(10, 0))
        self.actualizar_tabla_qrs()

    def actualizar_miniatura_qr_form(self, ruta):
        photo = self.cargar_photo_image(ruta, size=(120, 120))
        if photo:
            self._img_ref_qr_form = photo
            self.lbl_img_qr_form.config(image=photo, text="")
        else:
            self._img_ref_qr_form = None
            self.lbl_img_qr_form.config(image="", text="Sin imagen\nQR")

    def seleccionar_imagen_qr(self):
        ruta = filedialog.askopenfilename(
            title="Seleccionar imagen QR",
            filetypes=[("Imágenes", "*.png *.jpg *.jpeg *.webp *.bmp")],
        )
        if ruta:
            self.ruta_imagen_qr_form = ruta
            self.actualizar_miniatura_qr_form(ruta)

    def limpiar_formulario_qr(self):
        self.qr_id_en_edicion = None
        self.ruta_imagen_qr_form = ""
        self.lbl_titulo_qr_form.config(text="// AGREGAR CÓDIGO QR DE COBRO")
        self.ent_qr_titulo.delete(0, tk.END)
        self.ent_qr_banco.delete(0, tk.END)
        self.ent_qr_titular.delete(0, tk.END)
        self.var_qr_activo.set(1)
        self.actualizar_miniatura_qr_form("")

    def cargar_qr_para_editar(self):
        sel = self.tree_qrs.selection()
        if not sel:
            return
        qr_id = int(self.tree_qrs.item(sel[0], "values")[0])
        qr = self.db.obtener_qr_por_id(qr_id)
        if not qr:
            return
        self.qr_id_en_edicion = qr["id"]
        self.ruta_imagen_qr_form = qr["imagen"]
        self.lbl_titulo_qr_form.config(text=f"// MODIFICANDO QR #{qr['id']}")
        self.ent_qr_titulo.delete(0, tk.END)
        self.ent_qr_titulo.insert(0, qr["titulo"])
        self.ent_qr_banco.delete(0, tk.END)
        self.ent_qr_banco.insert(0, qr["banco"])
        self.ent_qr_titular.delete(0, tk.END)
        self.ent_qr_titular.insert(0, qr["titular"])
        self.var_qr_activo.set(1 if qr["activo"] else 0)
        self.actualizar_miniatura_qr_form(qr["imagen"])

    def guardar_qr_crud(self):
        titulo = self.ent_qr_titulo.get().strip()
        banco = self.ent_qr_banco.get().strip()
        titular = self.ent_qr_titular.get().strip()
        activo = int(self.var_qr_activo.get())
        if not titulo or not banco or not titular or not self.ruta_imagen_qr_form:
            messagebox.showwarning("Campos incompletos", "Completa todos los campos y sube el QR.")
            return
        ruta_guardada = self.ruta_imagen_qr_form
        if not ruta_guardada.startswith("imagenes_qr"):
            ruta_guardada = self.db.copiar_imagen_qr(ruta_guardada)
        if self.qr_id_en_edicion:
            self.db.actualizar_qr(self.qr_id_en_edicion, titulo, banco, titular, ruta_guardada, activo)
        else:
            self.db.insertar_qr(titulo, banco, titular, ruta_guardada, activo)
        self.limpiar_formulario_qr()
        self.actualizar_tabla_qrs()
        self.refrescar_selector_qr_pos()

    def eliminar_qr_seleccionado(self):
        sel = self.tree_qrs.selection()
        if not sel:
            return
        qr_id = int(self.tree_qrs.item(sel[0], "values")[0])
        self.db.eliminar_qr(qr_id)
        self.actualizar_tabla_qrs()
        self.refrescar_selector_qr_pos()

    def actualizar_tabla_qrs(self):
        if not hasattr(self, "tree_qrs"):
            return
        for item in self.tree_qrs.get_children():
            self.tree_qrs.delete(item)
        for q in self.db.obtener_qrs(solo_activos=False):
            self.tree_qrs.insert(
                "", "end", values=(q["id"], q["titulo"], q["banco"], q["titular"], "ACTIVO" if q["activo"] else "INACTIVO")
            )

    def al_seleccionar_qr_tabla(self, _event=None):
        sel = self.tree_qrs.selection()
        if not sel:
            return
        qr_id = int(self.tree_qrs.item(sel[0], "values")[0])
        qr = self.db.obtener_qr_por_id(qr_id)
        if not qr:
            return
        self.lbl_info_qr_tabla.config(text=f"{qr['titulo']}\n({qr['banco']})")
        photo = self.cargar_photo_image(qr["imagen"], size=(190, 190))
        if photo:
            self._img_ref_qr_tabla = photo
            self.lbl_preview_qr_tabla.config(image=photo, text="")

    # ==================== PESTAÑA: MI PERFIL ====================
    def construir_tab_perfil(self, parent):
        contenedor = tk.Frame(parent, bg=BG_OSCURO)
        contenedor.pack(fill="both", expand=True, padx=10, pady=8)

        card_foto = self.crear_tarjeta_tech(contenedor, acento=CIAN_NEON, padx=22, pady=20)
        card_foto.pack(side="left", fill="y", padx=(0, 12))
        card_foto.configure(width=340)
        izq = card_foto.cuerpo

        tk.Label(izq, text="// FOTO DE PERFIL", font=("Consolas", 11, "bold"), bg=BG_PANEL, fg=CIAN_NEON).pack(
            anchor="w", pady=(0, 14)
        )
        marco_foto = tk.Frame(
            izq, bg=BG_INPUT, width=210, height=210, highlightbackground=AZUL_NEON, highlightthickness=1
        )
        marco_foto.pack(pady=(0, 14))
        marco_foto.pack_propagate(False)

        self.lbl_foto_perfil = tk.Label(
            marco_foto, text="Sin foto\nde perfil", font=("Segoe UI", 10), bg=BG_INPUT, fg=TEXTO_GRIS, compound="center"
        )
        self.lbl_foto_perfil.pack(fill="both", expand=True)

        self.crear_boton_tech(
            izq,
            "📷 SUBIR / CAMBIAR FOTO",
            bg=AZUL_NEON,
            fg=BG_OSCURO,
            command=self.seleccionar_foto_perfil,
            padx=14,
            pady=8,
            font_size=9,
            fill="x",
        )
        btn_quitar_foto = self.crear_boton_tech(
            izq,
            "✕ Quitar foto",
            bg=BG_TARJETA,
            fg=ROJO_NEON,
            command=self.quitar_foto_perfil,
            padx=10,
            pady=5,
            font_size=9,
            fill="x",
        )
        btn_quitar_foto.pack_configure(pady=(8, 16))

        card_datos = self.crear_tarjeta_tech(contenedor, acento=BORDE_TECH, padx=24, pady=20)
        card_datos.pack(side="right", fill="both", expand=True)
        der = card_datos.cuerpo

        tk.Label(
            der, text="// DATOS PERSONALES Y SEGURIDAD", font=("Consolas", 11, "bold"), bg=BG_PANEL, fg=CIAN_NEON
        ).pack(anchor="w", pady=(0, 14))

        tk.Label(der, text="NOMBRE COMPLETO:", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS).pack(
            anchor="w"
        )
        self.ent_perfil_nombre = self.crear_input_tech(der, font_size=10)
        self.ent_perfil_nombre.pack(fill="x", pady=(4, 12), ipady=5)
        self.ent_perfil_nombre.insert(0, self.usuario_actual.get("nombre", ""))

        tk.Label(der, text="CORREO ELECTRÓNICO:", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS).pack(
            anchor="w"
        )
        self.ent_perfil_correo = self.crear_input_tech(der, font_size=10)
        self.ent_perfil_correo.pack(fill="x", pady=(4, 12), ipady=5)
        self.ent_perfil_correo.insert(0, self.usuario_actual.get("correo", ""))

        tk.Label(der, text="TELÉFONO:", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS).pack(anchor="w")
        self.ent_perfil_telefono = self.crear_input_tech(der, font_size=10)
        self.ent_perfil_telefono.pack(fill="x", pady=(4, 12), ipady=5)
        self.ent_perfil_telefono.insert(0, self.usuario_actual.get("telefono", "") or "")

        tk.Label(
            der,
            text="NUEVA CONTRASEÑA (RESPETA MAYÚSCULAS - DEJAR VACÍO PARA NO CAMBIAR):",
            font=("Consolas", 9, "bold"),
            bg=BG_PANEL,
            fg=TEXTO_GRIS,
        ).pack(anchor="w")
        self.ent_perfil_pass = self.crear_input_tech(der, font_size=10)
        self.ent_perfil_pass.pack(fill="x", pady=(4, 16), ipady=5)

        self.crear_boton_tech(
            der,
            "💾 GUARDAR CAMBIOS DE MI PERFIL",
            bg=CIAN_NEON,
            fg=BG_OSCURO,
            command=self.guardar_datos_perfil,
            padx=18,
            pady=9,
            font_size=10,
            fill="x",
        )

        if self.usuario_actual["rol"] == "DUEÑO":
            tk.Frame(der, bg=BORDE_TECH, height=1).pack(fill="x", pady=18)
            tk.Label(
                der, text="// CONFIGURACIÓN SMTP GMAIL", font=("Consolas", 10, "bold"), bg=BG_PANEL, fg=AMBAR_TECH
            ).pack(anchor="w", pady=(0, 8))

            fila_smtp = tk.Frame(der, bg=BG_PANEL)
            fila_smtp.pack(fill="x", pady=(0, 10))
            col_s1 = tk.Frame(fila_smtp, bg=BG_PANEL)
            col_s1.pack(side="left", fill="x", expand=True, padx=(0, 8))
            tk.Label(col_s1, text="GMAIL REMITENTE:", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS).pack(
                anchor="w"
            )
            self.ent_smtp_user = self.crear_input_tech(col_s1, font_size=10)
            self.ent_smtp_user.pack(fill="x", pady=(3, 0), ipady=5)
            self.ent_smtp_user.insert(0, self.db.obtener_config("smtp_gmail_user", ""))

            col_s2 = tk.Frame(fila_smtp, bg=BG_PANEL)
            col_s2.pack(side="right", fill="x", expand=True, padx=(8, 0))
            tk.Label(
                col_s2, text="CONTRASEÑA DE APLICACIÓN:", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS
            ).pack(anchor="w")
            self.ent_smtp_pass = self.crear_input_tech(col_s2, show="•", font_size=10)
            self.ent_smtp_pass.pack(fill="x", pady=(3, 0), ipady=5)
            self.ent_smtp_pass.insert(0, self.db.obtener_config("smtp_gmail_pass", ""))

            self.crear_boton_tech(
                der,
                "📧 GUARDAR CONFIGURACIÓN GMAIL",
                bg=AMBAR_TECH,
                fg=BG_OSCURO,
                command=self.guardar_config_smtp,
                padx=14,
                pady=7,
                font_size=9,
                fill="x",
            )

        self.actualizar_preview_foto_perfil(self.usuario_actual.get("foto", ""))

    def actualizar_preview_foto_perfil(self, ruta):
        photo = self.cargar_photo_image(ruta, size=(195, 195))
        if photo:
            self._img_ref_perfil = photo
            self.lbl_foto_perfil.config(image=photo, text="")
        else:
            self._img_ref_perfil = None
            self.lbl_foto_perfil.config(image="", text="Sin foto\nde perfil")

    def seleccionar_foto_perfil(self):
        ruta = filedialog.askopenfilename(
            title="Seleccionar foto", filetypes=[("Imágenes", "*.png *.jpg *.jpeg *.webp *.bmp")]
        )
        if ruta:
            self.ruta_foto_perfil_temp = ruta
            self.actualizar_preview_foto_perfil(ruta)

    def quitar_foto_perfil(self):
        self.ruta_foto_perfil_temp = ""
        self.actualizar_preview_foto_perfil("")

    def guardar_datos_perfil(self):
        nombre = self.ent_perfil_nombre.get().strip()
        correo = self.ent_perfil_correo.get().strip()
        telefono = self.ent_perfil_telefono.get().strip()
        nueva_pass = self.ent_perfil_pass.get().strip()
        if not nombre or not correo:
            return
        ruta_foto_final = self.ruta_foto_perfil_temp
        if ruta_foto_final and not ruta_foto_final.startswith("imagenes_perfiles"):
            ruta_foto_final = self.db.copiar_foto_perfil(ruta_foto_final, self.usuario_actual["id"])
        self.db.actualizar_perfil_usuario(
            self.usuario_actual["id"], nombre, correo, telefono, ruta_foto_final, nueva_pass if nueva_pass else None
        )
        self.usuario_actual = self.db.obtener_usuario_por_id(self.usuario_actual["id"])
        self.ent_perfil_pass.delete(0, tk.END)
        self.refrescar_badge_usuario()
        messagebox.showinfo("Perfil Actualizado", "Cambios guardados.")

    def guardar_config_smtp(self):
        self.db.guardar_config("smtp_gmail_user", self.ent_smtp_user.get().strip())
        self.db.guardar_config("smtp_gmail_pass", self.ent_smtp_pass.get().strip().replace(" ", ""))
        messagebox.showinfo("Configurado", "Credenciales Gmail guardadas.")

    def construir_pantalla_bloqueada(self, parent, seccion):
        marco = tk.Frame(parent, bg=BG_PANEL, padx=44, pady=40, highlightbackground=ROJO_NEON, highlightthickness=1)
        marco.pack(expand=True, pady=60)
        tk.Label(
            marco, text="🔒 NIVEL DE ACCESO INSUFICIENTE", font=("Consolas", 16, "bold"), bg=BG_PANEL, fg=ROJO_NEON
        ).pack(pady=(0, 10))
        tk.Label(
            marco,
            text=f"El módulo '{seccion}' requiere privilegios de DUEÑO.",
            font=("Segoe UI", 10),
            bg=BG_PANEL,
            fg=TEXTO_GRIS,
        ).pack()

    # ==================== PESTAÑA 1: CATÁLOGO Y POS ====================
    def construir_tab_ventas(self, parent):
        barra_turno = tk.Frame(
            parent, bg=BG_PANEL, padx=14, pady=8, highlightbackground=AMBAR_TECH, highlightthickness=1
        )
        barra_turno.pack(fill="x", pady=(0, 8))

        self.lbl_estado_turno_pos = tk.Label(
            barra_turno, text="", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=AMBAR_TECH
        )
        self.lbl_estado_turno_pos.pack(side="left")

        self.btn_cerrar_turno_pos = self.crear_boton_tech(
            barra_turno,
            "🔒 Cerrar Turno y Arquear Caja",
            bg=ROJO_NEON,
            fg=TEXTO_BLANCO,
            command=self.abrir_modal_cierre_turno,
            padx=10,
            pady=4,
            font_size=8,
            side="right",
        )
        self.btn_abrir_turno_pos = self.crear_boton_tech(
            barra_turno,
            "🔓 Abrir Turno de Caja",
            bg=CIAN_NEON,
            fg=BG_OSCURO,
            command=self.abrir_modal_apertura_turno,
            padx=10,
            pady=4,
            font_size=8,
            side="right",
        )
        self.actualizar_barra_turno_pos()

        contenedor = tk.Frame(parent, bg=BG_OSCURO)
        contenedor.pack(fill="both", expand=True)

        card_izq = self.crear_tarjeta_tech(contenedor, acento=BORDE_TECH, padx=16, pady=12)
        card_izq.pack(side="left", fill="both", expand=True, padx=(0, 10))
        izq = card_izq.cuerpo

        tk.Label(izq, text="// CATÁLOGO DE PRODUCTOS", font=("Consolas", 11, "bold"), bg=BG_PANEL, fg=CIAN_NEON).pack(
            anchor="w"
        )

        frame_filtros = tk.Frame(izq, bg=BG_PANEL)
        frame_filtros.pack(fill="x", pady=8)

        categorias = ["Todos", "Coca Normal", "Coca Machucada", "Con Alcohol", "Sin Alcohol y Extras"]
        self.categoria_seleccionada = tk.StringVar(value="Todos")
        for cat in categorias:
            tk.Radiobutton(
                frame_filtros,
                text=cat,
                variable=self.categoria_seleccionada,
                value=cat,
                indicatoron=0,
                font=("Segoe UI", 9, "bold"),
                bg=BG_TARJETA,
                fg=TEXTO_BLANCO,
                selectcolor=AZUL_NEON,
                activebackground=AZUL_NEON,
                activeforeground=BG_OSCURO,
                padx=11,
                pady=5,
                relief="flat",
                cursor="hand2",
                command=self.actualizar_tabla_catalogo,
            ).pack(side="left", padx=(0, 6))

        frame_busqueda = tk.Frame(izq, bg=BG_PANEL)
        frame_busqueda.pack(fill="x", pady=(0, 10))
        tk.Label(
            frame_busqueda, text="BUSCAR (MAYÚSCULAS O MINÚSCULAS):", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS
        ).pack(side="left")
        self.entry_buscar = self.crear_input_tech(frame_busqueda, font_size=10)
        self.entry_buscar.pack(side="left", fill="x", expand=True, padx=8, ipady=5)
        self.entry_buscar.bind("<KeyRelease>", lambda e: self.actualizar_tabla_catalogo())

        zona_media = tk.Frame(izq, bg=BG_PANEL)
        zona_media.pack(fill="both", expand=True)

        cols = ("codigo", "nombre", "categoria", "precio", "stock")
        self.tree_catalogo = ttk.Treeview(zona_media, columns=cols, show="headings", height=11)
        self.tree_catalogo.heading("codigo", text="CÓD.")
        self.tree_catalogo.heading("nombre", text="PRODUCTO")
        self.tree_catalogo.heading("categoria", text="CATEGORÍA")
        self.tree_catalogo.heading("precio", text="PRECIO (Bs)")
        self.tree_catalogo.heading("stock", text="STOCK")
        self.tree_catalogo.column("codigo", width=70, anchor="center")
        self.tree_catalogo.column("nombre", width=290)
        self.tree_catalogo.column("categoria", width=150, anchor="center")
        self.tree_catalogo.column("precio", width=95, anchor="e")
        self.tree_catalogo.column("stock", width=65, anchor="center")
        self.tree_catalogo.tag_configure("stock_bajo", foreground=ROJO_NEON)
        self.tree_catalogo.pack(side="left", fill="both", expand=True)
        self.tree_catalogo.bind("<<TreeviewSelect>>", self.al_seleccionar_catalogo)

        panel_img = tk.Frame(
            zona_media,
            bg=BG_INPUT,
            width=210,
            padx=10,
            pady=10,
            highlightbackground=BORDE_TECH,
            highlightthickness=1,
        )
        panel_img.pack(side="right", fill="y", padx=(10, 0))
        panel_img.pack_propagate(False)

        tk.Label(panel_img, text="[ VISTA PREVIA ]", font=("Consolas", 9, "bold"), bg=BG_INPUT, fg=AZUL_NEON).pack(
            pady=(0, 8)
        )
        self.lbl_img_pos = tk.Label(
            panel_img,
            text="Selecciona un\nproducto para\nver su imagen",
            font=("Segoe UI", 9),
            bg=BG_TARJETA,
            fg=TEXTO_GRIS,
            width=165,
            height=165,
            compound="center",
        )
        self.lbl_img_pos.pack()
        self.lbl_nombre_img_pos = tk.Label(
            panel_img, text="", font=("Segoe UI", 9, "bold"), bg=BG_INPUT, fg=TEXTO_BLANCO, wraplength=185
        )
        self.lbl_nombre_img_pos.pack(pady=(8, 0))

        frame_add = tk.Frame(izq, bg=BG_PANEL)
        frame_add.pack(fill="x", pady=(12, 2))
        tk.Label(frame_add, text="CANTIDAD:", font=("Consolas", 10, "bold"), bg=BG_PANEL, fg=TEXTO_BLANCO).pack(
            side="left"
        )
        self.spin_cantidad = tk.Spinbox(
            frame_add,
            from_=1,
            to=100,
            width=6,
            font=("Consolas", 11, "bold"),
            bg=BG_INPUT,
            fg=CIAN_NEON,
            relief="flat",
            highlightbackground=BORDE_TECH,
            highlightthickness=1,
        )
        self.spin_cantidad.pack(side="left", padx=10, ipady=4)
        self.crear_boton_tech(
            frame_add,
            "➕ AGREGAR AL CARRITO",
            bg=CIAN_NEON,
            fg=BG_OSCURO,
            command=self.agregar_al_carrito,
            padx=16,
            pady=7,
            font_size=9,
            side="right",
        )

        # Panel Derecho: Cliente + Carrito + Cobro
        card_der = self.crear_tarjeta_tech(contenedor, acento=AZUL_NEON, padx=16, pady=12)
        card_der.pack(side="right", fill="y")
        card_der.configure(width=440)
        der = card_der.cuerpo

        tk.Label(der, text="// CLIENTE Y DETALLE DE VENTA", font=("Consolas", 11, "bold"), bg=BG_PANEL, fg=AZUL_NEON).pack(
            anchor="w", pady=(0, 6)
        )

        fila_cli = tk.Frame(der, bg=BG_PANEL)
        fila_cli.pack(fill="x", pady=(0, 8))
        self.combo_cliente_pos = ttk.Combobox(fila_cli, state="readonly", font=("Segoe UI", 9))
        self.combo_cliente_pos.pack(side="left", fill="x", expand=True, padx=(0, 6))
        self.crear_boton_tech(
            fila_cli,
            "+ Cliente",
            bg=VIOLETA_TECH,
            fg=TEXTO_BLANCO,
            command=self.abrir_registro_rapido_cliente_pos,
            padx=10,
            pady=4,
            font_size=8,
            side="right",
        )
        self.refrescar_selector_clientes_pos()

        cols_carrito = ("producto", "cant", "subtotal")
        self.tree_carrito = ttk.Treeview(der, columns=cols_carrito, show="headings", height=7)
        self.tree_carrito.heading("producto", text="PRODUCTO")
        self.tree_carrito.heading("cant", text="CANT.")
        self.tree_carrito.heading("subtotal", text="SUBTOTAL")
        self.tree_carrito.column("producto", width=215)
        self.tree_carrito.column("cant", width=55, anchor="center")
        self.tree_carrito.column("subtotal", width=95, anchor="e")
        self.tree_carrito.pack(fill="both", expand=True)

        btn_quitar = self.crear_boton_tech(
            der,
            "✕ Quitar seleccionado",
            bg=BG_TARJETA,
            fg=ROJO_NEON,
            command=self.quitar_del_carrito,
            padx=10,
            pady=4,
            font_size=9,
        )
        btn_quitar.pack(anchor="e", pady=(6, 8))

        marco_total = tk.Frame(
            der, bg=BG_INPUT, padx=14, pady=10, highlightbackground=CIAN_NEON, highlightthickness=1
        )
        marco_total.pack(fill="x", pady=(0, 10))
        self.lbl_total = tk.Label(
            marco_total, text="TOTAL: Bs 0.00", font=("Consolas", 15, "bold"), bg=BG_INPUT, fg=CIAN_NEON
        )
        self.lbl_total.pack(anchor="e")

        fila_metodo = tk.Frame(der, bg=BG_PANEL)
        fila_metodo.pack(fill="x", pady=(0, 10))

        self.metodo_pago_var = tk.StringVar(value="EFECTIVO")
        for texto_m, val_m in [("💵 EFECTIVO", "EFECTIVO"), ("📱 PAGO QR", "QR")]:
            tk.Radiobutton(
                fila_metodo,
                text=texto_m,
                variable=self.metodo_pago_var,
                value=val_m,
                indicatoron=0,
                font=("Segoe UI", 9, "bold"),
                bg=BG_TARJETA,
                fg=TEXTO_BLANCO,
                selectcolor=CIAN_NEON,
                activebackground=CIAN_NEON,
                activeforeground=BG_OSCURO,
                padx=14,
                pady=6,
                relief="flat",
                cursor="hand2",
                command=self.alternar_modo_pago_pos,
            ).pack(side="left", fill="x", expand=True, padx=(0, 6))

        self.frame_dinamico_pago = tk.Frame(der, bg=BG_PANEL)
        self.frame_dinamico_pago.pack(fill="x", pady=(0, 10))

        self.subpanel_efectivo = tk.Frame(self.frame_dinamico_pago, bg=BG_PANEL)
        tk.Label(
            self.subpanel_efectivo, text="EFECTIVO RECIBIDO (Bs):", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS
        ).pack(side="left", pady=4)
        self.entry_pago = self.crear_input_tech(self.subpanel_efectivo, width=14, justify="right", font_size=11)
        self.entry_pago.pack(side="right", ipady=5)

        self.subpanel_qr = tk.Frame(self.frame_dinamico_pago, bg=BG_PANEL)
        self.combo_qr_pos = ttk.Combobox(self.subpanel_qr, state="readonly", font=("Segoe UI", 9))
        self.combo_qr_pos.pack(fill="x", pady=(0, 6))
        self.crear_boton_tech(
            self.subpanel_qr,
            "📲 MOSTRAR QR PARA COBRAR",
            bg=AZUL_NEON,
            fg=BG_OSCURO,
            command=self.abrir_ventana_cobro_qr,
            padx=10,
            pady=6,
            font_size=9,
            fill="x",
        )

        self.crear_boton_tech(
            der,
            "⚡ COBRAR Y GENERAR TICKET",
            bg=AMBAR_TECH,
            fg=BG_OSCURO,
            command=self.finalizar_venta,
            padx=14,
            pady=9,
            font_size=10,
            fill="x",
        )

        self.refrescar_selector_qr_pos()
        self.alternar_modo_pago_pos()
        self.actualizar_tabla_catalogo()

    # --- TURNOS DE CAJA ---
    def actualizar_barra_turno_pos(self):
        if not hasattr(self, "lbl_estado_turno_pos"):
            return
        turno = self.db.obtener_turno_abierto()
        if turno:
            tot = self.db.calcular_totales_turno(turno["id"])
            esperado = float(turno["monto_inicial"]) + tot["efectivo"]
            self.lbl_estado_turno_pos.config(
                text=(
                    f"🟢 TURNO #{turno['id']} ABIERTO ({turno['usuario_nombre']})  |  "
                    f"Inicial: Bs {turno['monto_inicial']:.2f}  |  "
                    f"Efectivo Gaveta: Bs {esperado:.2f}  |  QR: Bs {tot['qr']:.2f}"
                ),
                fg=CIAN_NEON,
            )
            self.btn_abrir_turno_pos.pack_forget()
            self.btn_cerrar_turno_pos.pack(side="right")
        else:
            self.lbl_estado_turno_pos.config(
                text="🟡 CAJA CERRADA: Abre un turno ingresando el efectivo inicial antes de vender.",
                fg=AMBAR_TECH,
            )
            self.btn_cerrar_turno_pos.pack_forget()
            self.btn_abrir_turno_pos.pack(side="right")

    def abrir_modal_apertura_turno(self):
        if self.db.obtener_turno_abierto():
            return
        monto_str = simpledialog.askstring(
            "Apertura de Caja",
            f"Operador: {self.usuario_actual['nombre']}\nIngresa el monto inicial en efectivo (Bs):",
            initialvalue="100.00",
            parent=self.root,
        )
        if monto_str is None:
            return
        try:
            monto = float(monto_str)
            if monto < 0:
                raise ValueError
        except ValueError:
            messagebox.showerror("Monto inválido", "Ingresa un monto numérico válido.")
            return
        self.db.abrir_turno_caja(self.usuario_actual["id"], self.usuario_actual["nombre"], monto)
        self.actualizar_barra_turno_pos()
        if hasattr(self, "tree_turnos"):
            self.actualizar_tabla_turnos()

    def abrir_modal_cierre_turno(self):
        turno = self.db.obtener_turno_abierto()
        if not turno:
            return
        tot = self.db.calcular_totales_turno(turno["id"])
        esperado = float(turno["monto_inicial"]) + tot["efectivo"]

        modal = tk.Toplevel(self.root)
        modal.title(f"Arqueo de Caja - Turno #{turno['id']}")
        modal.geometry("450x420")
        modal.configure(bg=BG_PANEL)
        modal.transient(self.root)
        modal.grab_set()

        marco = tk.Frame(modal, bg=BG_PANEL, padx=24, pady=20)
        marco.pack(fill="both", expand=True)

        resumen = (
            f"Responsable         : {turno['usuario_nombre']}\n"
            f"Fondo Inicial       : Bs {turno['monto_inicial']:.2f}\n"
            f"Ventas en Efectivo  : Bs {tot['efectivo']:.2f}\n"
            f"Ventas por QR       : Bs {tot['qr']:.2f}\n"
            f"EFECTIVO ESPERADO   : Bs {esperado:.2f}"
        )
        tk.Label(
            marco, text=resumen, font=("Consolas", 10), bg=BG_INPUT, fg=TEXTO_BLANCO, justify="left", padx=12, pady=10
        ).pack(fill="x", pady=(0, 12))

        tk.Label(marco, text="EFECTIVO CONTADO EN GAVETA (Bs):", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=AMBAR_TECH).pack(
            anchor="w"
        )
        ent_declarado = self.crear_input_tech(marco, font_size=11, justify="right")
        ent_declarado.pack(fill="x", pady=(4, 10), ipady=5)
        ent_declarado.insert(0, f"{esperado:.2f}")

        tk.Label(marco, text="OBSERVACIONES:", font=("Consolas", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS).pack(anchor="w")
        ent_obs = self.crear_input_tech(marco, font_size=10)
        ent_obs.pack(fill="x", pady=(4, 14), ipady=5)

        def confirmar_cierre():
            try:
                declarado = float(ent_declarado.get())
            except ValueError:
                return
            self.db.cerrar_turno_caja(turno["id"], declarado, ent_obs.get().strip())
            modal.destroy()
            self.actualizar_barra_turno_pos()
            if hasattr(self, "tree_turnos"):
                self.actualizar_tabla_turnos()

        self.crear_boton_tech(
            marco,
            "🔒 CONFIRMAR CIERRE DE TURNO",
            bg=ROJO_NEON,
            fg=TEXTO_BLANCO,
            command=confirmar_cierre,
            padx=12,
            pady=9,
            font_size=9,
            fill="x",
        )

    def refrescar_selector_qr_pos(self):
        if not hasattr(self, "combo_qr_pos"):
            return
        qrs_activos = self.db.obtener_qrs(solo_activos=True)
        self.mapa_qrs_pos = {}
        opciones = []
        for q in qrs_activos:
            etiqueta = f"#{q['id']} - {q['titulo']} ({q['banco']})"
            self.mapa_qrs_pos[etiqueta] = q
            opciones.append(etiqueta)
        if opciones:
            self.combo_qr_pos["values"] = opciones
            self.combo_qr_pos.current(0)
        else:
            self.combo_qr_pos["values"] = ["(Sin QR activo)"]
            self.combo_qr_pos.current(0)

    def alternar_modo_pago_pos(self):
        metodo = self.metodo_pago_var.get()
        self.subpanel_efectivo.pack_forget()
        self.subpanel_qr.pack_forget()
        if metodo == "QR":
            self.refrescar_selector_qr_pos()
            self.subpanel_qr.pack(fill="x")
        else:
            self.subpanel_efectivo.pack(fill="x")

    def abrir_ventana_cobro_qr(self):
        if not self.carrito:
            return
        qr_data = self.mapa_qrs_pos.get(self.combo_qr_pos.get())
        if not qr_data:
            messagebox.showwarning("Sin QR", "El dueño debe activar un código QR primero.")
            return
        total = sum(i["precio"] * i["cantidad"] for i in self.carrito)

        modal = tk.Toplevel(self.root)
        modal.title(f"Cobro QR - {qr_data['titulo']}")
        modal.geometry("430x560")
        modal.configure(bg=BG_PANEL)
        modal.transient(self.root)
        modal.grab_set()

        marco = tk.Frame(modal, bg=BG_PANEL, padx=24, pady=18)
        marco.pack(fill="both", expand=True)

        tk.Label(marco, text=f"// PAGO QR • {qr_data['banco']}", font=("Consolas", 12, "bold"), bg=BG_PANEL, fg=CIAN_NEON).pack()
        tk.Label(marco, text=f"Titular: {qr_data['titular']}", font=("Segoe UI", 9, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS).pack(
            pady=(0, 10)
        )

        marco_qr = tk.Frame(marco, bg="#FFFFFF", width=250, height=250)
        marco_qr.pack(pady=(0, 12))
        marco_qr.pack_propagate(False)
        photo_qr = self.cargar_photo_image(qr_data["imagen"], size=(240, 240))
        lbl_qr = tk.Label(marco_qr, bg="#FFFFFF")
        lbl_qr.pack(fill="both", expand=True)
        if photo_qr:
            self._img_ref_qr_modal = photo_qr
            lbl_qr.config(image=photo_qr)

        tk.Label(
            marco, text=f"MONTO A TRANSFERIR: Bs {total:.2f}", font=("Consolas", 13, "bold"), bg=BG_INPUT, fg=AMBAR_TECH, pady=8
        ).pack(fill="x", pady=(0, 10))

        tk.Label(marco, text="N° DE OPERACIÓN / REFERENCIA:", font=("Consolas", 8, "bold"), bg=BG_PANEL, fg=TEXTO_GRIS).pack(
            anchor="w"
        )
        ent_ref = self.crear_input_tech(marco, font_size=10)
        ent_ref.pack(fill="x", pady=(3, 12), ipady=4)

        def confirmar_pago_qr():
            ref = ent_ref.get().strip()
            ref_final = f"{qr_data['banco']} ({qr_data['titulo']})" + (f" - Ref: {ref}" if ref else "")
            modal.destroy()
            self.procesar_registro_venta(metodo_pago="QR", pago_efectivo=total, referencia_pago=ref_final)

        self.crear_boton_tech(
            marco,
            "✅ PAGO QR VERIFICADO • EMITIR TICKET",
            bg=CIAN_NEON,
            fg=BG_OSCURO,
            command=confirmar_pago_qr,
            padx=12,
            pady=9,
            font_size=9,
            fill="x",
        )

    def al_seleccionar_catalogo(self, _event=None):
        sel = self.tree_catalogo.selection()
        if not sel:
            return
        codigo = self.tree_catalogo.item(sel[0], "values")[0]
        prod = self.db.obtener_producto_por_codigo(codigo)
        if not prod:
            return
        self.lbl_nombre_img_pos.config(text=prod["nombre"])
        photo = self.cargar_photo_image(prod["imagen"], size=(155, 155))
        if photo:
            self._img_ref_pos = photo
            self.lbl_img_pos.config(image=photo, text="")
        else:
            self._img_ref_pos = None
            self.lbl_img_pos.config(image="", text="Sin imagen\nasignada")

    def actualizar_tabla_catalogo(self):
        for item in self.tree_catalogo.get_children():
            self.tree_catalogo.delete(item)
        cat = self.categoria_seleccionada.get()
        texto = self.entry_buscar.get().strip()
        for prod in self.db.obtener_productos(categoria=cat, busqueda=texto):
            tags = ("stock_bajo",) if prod["stock"] <= 5 else ()
            self.tree_catalogo.insert(
                "",
                "end",
                values=(prod["codigo"], prod["nombre"], prod["categoria"], f"{prod['precio']:.2f}", prod["stock"]),
                tags=tags,
            )

    def agregar_al_carrito(self):
        sel = self.tree_catalogo.selection()
        if not sel:
            return
        codigo = self.tree_catalogo.item(sel[0], "values")[0]
        try:
            cantidad = int(self.spin_cantidad.get())
            if cantidad <= 0:
                raise ValueError
        except ValueError:
            return
        producto = self.db.obtener_producto_por_codigo(codigo)
        if not producto:
            return
        en_carrito = next((c for c in self.carrito if c["codigo"] == codigo), None)
        cant_actual = en_carrito["cantidad"] if en_carrito else 0
        if cant_actual + cantidad > producto["stock"]:
            messagebox.showwarning("Stock Insuficiente", f"Solo hay {producto['stock']} unidades.")
            return
        if en_carrito:
            en_carrito["cantidad"] += cantidad
        else:
            self.carrito.append({
                "codigo": producto["codigo"],
                "nombre": producto["nombre"],
                "categoria": producto["categoria"],
                "costo": float(producto.get("costo", 0.0)),
                "precio": float(producto["precio"]),
                "cantidad": cantidad,
            })
        self.actualizar_tabla_carrito()

    def quitar_del_carrito(self):
        sel = self.tree_carrito.selection()
        if sel:
            self.carrito.pop(self.tree_carrito.index(sel[0]))
            self.actualizar_tabla_carrito()

    def actualizar_tabla_carrito(self):
        for item in self.tree_carrito.get_children():
            self.tree_carrito.delete(item)
        total = 0.0
        for item in self.carrito:
            sub = item["precio"] * item["cantidad"]
            total += sub
            self.tree_carrito.insert("", "end", values=(item["nombre"], item["cantidad"], f"Bs {sub:.2f}"))
        self.lbl_total.config(text=f"TOTAL: Bs {total:.2f}")

    def generar_ticket_txt(
        self,
        venta_id,
        fecha_str,
        vendedor,
        cliente_nombre,
        items_vendidos,
        total_venta,
        pago,
        cambio,
        metodo_pago,
        referencia_pago,
    ):
        os.makedirs(TICKETS_DIR, exist_ok=True)
        ruta_ticket = os.path.join(TICKETS_DIR, f"ticket_{venta_id:04d}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt")
        lineas = [
            "==========================================",
            "   VERDECITO RV • LICORERIA & HOJA DE COCA",
            "           COMPROBANTE DE VENTA",
            "==========================================",
            f"Ticket N° : #{venta_id:04d}",
            f"Fecha     : {fecha_str}",
            f"Operador  : {vendedor}",
            f"Cliente   : {cliente_nombre}",
            f"Pago      : {metodo_pago}",
            "------------------------------------------",
        ]
        for item in items_vendidos:
            sub = item["precio"] * item["cantidad"]
            lineas.append(f"{item['nombre'][:22]:<22} {item['cantidad']:>4} Bs {sub:>8.2f}")
        lineas.extend([
            "------------------------------------------",
            f"TOTAL A PAGAR : Bs {total_venta:>10.2f}",
            f"EFECTIVO      : Bs {pago:>10.2f}" if metodo_pago == "EFECTIVO" else f"PAGO QR       : Bs {total_venta:>10.2f}",
            f"CAMBIO        : Bs {cambio:>10.2f}" if metodo_pago == "EFECTIVO" else f"Ref: {referencia_pago}",
            "==========================================",
            "   ¡Gracias por brindar con VERDECITO RV!",
        ])
        with open(ruta_ticket, "w", encoding="utf-8") as f:
            f.write("\n".join(lineas))
        return ruta_ticket

    def finalizar_venta(self):
        if not self.carrito:
            return
        if self.metodo_pago_var.get() == "QR":
            self.abrir_ventana_cobro_qr()
            return
        total = sum(i["precio"] * i["cantidad"] for i in self.carrito)
        try:
            pago = float(self.entry_pago.get())
        except ValueError:
            messagebox.showerror("Error", "Ingresa un monto numérico en efectivo.")
            return
        if pago < total:
            messagebox.showwarning("Pago insuficiente", f"Faltan Bs {total - pago:.2f}.")
            return
        self.procesar_registro_venta(metodo_pago="EFECTIVO", pago_efectivo=pago, referencia_pago="")

    def procesar_registro_venta(self, metodo_pago, pago_efectivo, referencia_pago):
        """Registra la venta y genera/abre el comprobante sin ocultar errores."""
        try:
            turno_abierto = self.db.obtener_turno_abierto()
            turno_id = turno_abierto["id"] if turno_abierto else None
            cli_obj = self.mapa_clientes_pos.get(self.combo_cliente_pos.get())
            cliente_id = cli_obj["id"] if cli_obj else None
            cliente_nombre = cli_obj["nombre"] if cli_obj else "Cliente General (Mostrador)"

            total = sum(float(i["precio"]) * int(i["cantidad"]) for i in self.carrito)
            cambio = max(0.0, float(pago_efectivo) - total) if metodo_pago == "EFECTIVO" else 0.0
            items_copia = [dict(i) for i in self.carrito]

            venta_id, fecha_str, total_venta = self.db.registrar_venta(
                self.usuario_actual["nombre"],
                self.carrito,
                metodo_pago=metodo_pago,
                referencia_pago=referencia_pago,
                turno_id=turno_id,
                cliente_id=cliente_id,
                cliente_nombre=cliente_nombre,
            )
        except Exception as err:
            messagebox.showerror(
                "No se pudo registrar la venta",
                f"La venta no se completó. Revisa la conexión y los datos.\\n\\nDetalle: {err}",
                parent=self.root,
            )
            return

        # La venta ya está registrada: un fallo del archivo no debe duplicar el cobro.
        ruta_ticket = ""
        error_ticket = ""
        try:
            ruta_ticket = self.generar_ticket_txt(
                venta_id,
                fecha_str,
                self.usuario_actual["nombre"],
                cliente_nombre,
                items_copia,
                total_venta,
                pago_efectivo,
                cambio,
                metodo_pago,
                referencia_pago,
            )
        except Exception as err:
            error_ticket = str(err)

        self.carrito.clear()
        self.entry_pago.delete(0, tk.END)
        self.actualizar_tabla_carrito()
        self.actualizar_tabla_catalogo()
        self.actualizar_barra_turno_pos()
        if self.usuario_actual["rol"] == "DUEÑO":
            self.actualizar_tablas_dueno()
            self.actualizar_estadisticas()

        if ruta_ticket:
            try:
                if os.name == "nt":
                    os.startfile(os.path.normpath(ruta_ticket))
                else:
                    import subprocess
                    import sys
                    if sys.platform == "darwin":
                        subprocess.Popen(["open", ruta_ticket])
                    else:
                        subprocess.Popen(["xdg-open", ruta_ticket])
            except Exception as err:
                messagebox.showwarning(
                    "Venta registrada; ticket guardado",
                    f"La venta #{venta_id:04d} se registró correctamente, pero no se pudo abrir el ticket.\\n\\n"
                    f"Puedes abrirlo manualmente desde:\\n{ruta_ticket}\\n\\nDetalle: {err}",
                    parent=self.root,
                )
                return
            messagebox.showinfo(
                "Venta registrada",
                f"Ticket #{venta_id:04d} generado y abierto.\\n"
                f"Cliente: {cliente_nombre}\\nTotal: Bs {float(total_venta):.2f}\\n"
                f"Cambio: Bs {cambio:.2f}\\n\\n"
                f"Archivo: {ruta_ticket}",
                parent=self.root,
            )
        else:
            messagebox.showwarning(
                "Venta registrada; ticket pendiente",
                f"La venta #{venta_id:04d} se registró, pero no se pudo crear el ticket.\\n"
                f"Detalle: {error_ticket}\\n\\nNo vuelvas a cobrar esta venta.",
                parent=self.root,
            )

    # ==================== PESTAÑA 2: INVENTARIO ====================
    def construir_tab_inventario(self, parent):
        contenedor = tk.Frame(parent, bg=BG_OSCURO)
        contenedor.pack(fill="both", expand=True)

        card_form = self.crear_tarjeta_tech(contenedor, acento=BORDE_TECH, padx=18, pady=14)
        card_form.pack(side="left", fill="y", padx=(0, 10))
        card_form.configure(width=395)
        form = card_form.cuerpo

        self.lbl_titulo_form = tk.Label(
            form, text="// AGREGAR PRODUCTO", font=("Consolas", 11, "bold"), bg=BG_PANEL, fg=CIAN_NEON
        )
        self.lbl_titulo_form.pack(anchor="w", pady=(0, 8))

        campos = [
            ("CÓDIGO (ej. CM06):", "inv_codigo"),
            ("NOMBRE (RESPETA MAYÚSCULAS):", "inv_nombre"),
            ("COSTO DE COMPRA PROVEEDOR (Bs):", "inv_costo"),
            ("PRECIO DE VENTA AL PÚBLICO (Bs):", "inv_precio"),
            ("STOCK INICIAL:", "inv_stock"),
        ]
        self.entradas_inv = {}
        for etiqueta, clave in campos:
            tk.Label(form, text=etiqueta, bg=BG_PANEL, fg=TEXTO_GRIS, font=("Consolas", 9, "bold")).pack(anchor="w")
            ent = self.crear_input_tech(form, font_size=10)
            ent.pack(fill="x", pady=(2, 7), ipady=4)
            self.entradas_inv[clave] = ent

        tk.Label(form, text="CATEGORÍA:", bg=BG_PANEL, fg=TEXTO_GRIS, font=("Consolas", 9, "bold")).pack(anchor="w")
        self.combo_cat_inv = ttk.Combobox(
            form,
            values=["Coca Normal", "Coca Machucada", "Con Alcohol", "Sin Alcohol y Extras"],
            state="readonly",
            font=("Segoe UI", 10),
        )
        self.combo_cat_inv.current(1)
        self.combo_cat_inv.pack(fill="x", pady=(2, 8))

        fila_img = tk.Frame(form, bg=BG_PANEL)
        fila_img.pack(fill="x", pady=(2, 8))
        self.crear_boton_tech(
            fila_img,
            "🖼️ Examinar Imagen",
            bg=AZUL_NEON,
            fg=BG_OSCURO,
            command=self.seleccionar_imagen_producto,
            padx=10,
            pady=5,
            font_size=9,
            side="left",
        )
        self.lbl_img_form = tk.Label(
            fila_img, text="Sin foto", font=("Segoe UI", 8), bg=BG_TARJETA, fg=TEXTO_GRIS, width=70, height=70
        )
        self.lbl_img_form.pack(side="right")

        fila_botones_crud = tk.Frame(form, bg=BG_PANEL)
        fila_botones_crud.pack(fill="x", pady=(4, 10))
        btn_guardar = self.crear_boton_tech(
            fila_botones_crud,
            "💾 GUARDAR",
            bg=CIAN_NEON,
            fg=BG_OSCURO,
            command=self.guardar_producto_crud,
            padx=10,
            pady=7,
            font_size=9,
            side="left",
            fill="x",
            expand=True,
        )
        btn_guardar.pack_configure(padx=(0, 6))
        self.crear_boton_tech(
            fila_botones_crud,
            "Limpiar",
            bg=BG_TARJETA,
            fg=TEXTO_BLANCO,
            command=self.limpiar_formulario_inv,
            padx=10,
            pady=7,
            font_size=9,
            side="right",
        )

        tk.Frame(form, bg=BORDE_TECH, height=1).pack(fill="x", pady=4)
        fila_stock = tk.Frame(form, bg=BG_PANEL)
        fila_stock.pack(fill="x", pady=(6, 0))
        self.entry_reponer = self.crear_input_tech(fila_stock, width=8, font_size=10)
        self.entry_reponer.pack(side="left", ipady=4, padx=(0, 6))
        btn_rep = self.crear_boton_tech(
            fila_stock,
            "+ Sumar",
            bg=AMBAR_TECH,
            fg=BG_OSCURO,
            command=self.reponer_stock,
            padx=8,
            pady=6,
            font_size=9,
            side="left",
            fill="x",
            expand=True,
        )
        btn_rep.pack_configure(padx=(0, 6))
        self.crear_boton_tech(
            fila_stock,
            "⚠️ Merma",
            bg=ROJO_NEON,
            fg=TEXTO_BLANCO,
            command=self.registrar_merma_seleccionada,
            padx=8,
            pady=6,
            font_size=9,
            side="right",
        )

        card_der = self.crear_tarjeta_tech(contenedor, acento=BORDE_TECH, padx=16, pady=14)
        card_der.pack(side="right", fill="both", expand=True)
        der = card_der.cuerpo

        cabecera_der = tk.Frame(der, bg=BG_PANEL)
        cabecera_der.pack(fill="x", pady=(0, 10))
        tk.Label(
            cabecera_der,
            text="// INVENTARIO Y MÁRGENES DE GANANCIA",
            font=("Consolas", 11, "bold"),
            bg=BG_PANEL,
            fg=CIAN_NEON,
        ).pack(side="left")

        self.crear_boton_tech(
            cabecera_der,
            "📘 Word (.DOCX)",
            bg=AZUL_NEON,
            fg=BG_OSCURO,
            command=self.exportar_inventario_word,
            padx=10,
            pady=5,
            font_size=9,
            side="right",
        )
        btn_elim = self.crear_boton_tech(
            cabecera_der,
            "🗑️ Eliminar",
            bg=ROJO_NEON,
            fg=TEXTO_BLANCO,
            command=self.eliminar_producto_seleccionado,
            padx=10,
            pady=5,
            font_size=9,
            side="right",
        )
        btn_elim.pack_configure(padx=(0, 6))
        btn_edit = self.crear_boton_tech(
            cabecera_der,
            "✏️ Editar",
            bg=AMBAR_TECH,
            fg=BG_OSCURO,
            command=self.cargar_producto_para_editar,
            padx=10,
            pady=5,
            font_size=9,
            side="right",
        )
        btn_edit.pack_configure(padx=(0, 6))

        cols = ("codigo", "nombre", "categoria", "costo", "precio", "ganancia_u", "stock")
        self.tree_inv_dueno = ttk.Treeview(der, columns=cols, show="headings", height=14)
        for col, titulo in zip(
            cols, ["CÓD.", "PRODUCTO", "CATEGORÍA", "COSTO (Bs)", "VENTA (Bs)", "GANANCIA/U", "STOCK"]
        ):
            self.tree_inv_dueno.heading(col, text=titulo)
        self.tree_inv_dueno.column("codigo", width=65, anchor="center")
        self.tree_inv_dueno.column("nombre", width=250)
        self.tree_inv_dueno.column("categoria", width=140, anchor="center")
        self.tree_inv_dueno.column("costo", width=90, anchor="e")
        self.tree_inv_dueno.column("precio", width=90, anchor="e")
        self.tree_inv_dueno.column("ganancia_u", width=95, anchor="e")
        self.tree_inv_dueno.column("stock", width=65, anchor="center")
        self.tree_inv_dueno.tag_configure("stock_bajo", foreground=ROJO_NEON)
        self.tree_inv_dueno.pack(fill="both", expand=True)

        self.actualizar_tablas_dueno()

    def exportar_inventario_word(self):
        productos = self.db.obtener_productos()
        if not productos:
            return
        sello = datetime.now().strftime("%Y%m%d_%H%M%S")
        ruta = filedialog.asksaveasfilename(
            title="Guardar Inventario en Word (.DOCX)",
            initialdir=EXPORT_DIR,
            initialfile=f"Inventario_Verdecito_RV_{sello}.docx",
            defaultextension=".docx",
            filetypes=[("Documento Word", "*.docx")],
        )
        if not ruta:
            return

        doc = Document()
        titulo = doc.add_heading("REPORTE OFICIAL DE INVENTARIO Y COSTOS", level=1)
        titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        sub = doc.add_paragraph(
            f"VERDECITO RV • Licorería & Hoja de Coca  |  Fecha: {datetime.now().strftime('%d/%m/%Y %H:%M')}"
        )
        sub.alignment = WD_ALIGN_PARAGRAPH.CENTER

        tabla = doc.add_table(rows=1, cols=7)
        cabeceras = ["Código", "Producto", "Categoría", "Costo (Bs)", "Venta (Bs)", "Margen/U", "Stock"]
        for i, texto in enumerate(cabeceras):
            tabla.rows[0].cells[i].text = texto

        for p in productos:
            fila = tabla.add_row().cells
            fila[0].text = p["codigo"]
            fila[1].text = p["nombre"]
            fila[2].text = p["categoria"]
            fila[3].text = f"{p['costo']:.2f}"
            fila[4].text = f"{p['precio']:.2f}"
            fila[5].text = f"{(p['precio'] - p['costo']):.2f}"
            fila[6].text = str(p["stock"])

        estilizar_tabla_word(tabla)
        doc.add_paragraph("")
        capital = sum(p["costo"] * p["stock"] for p in productos)
        venta_esp = sum(p["precio"] * p["stock"] for p in productos)
        p_res = doc.add_paragraph()
        p_res.add_run(f"Capital Invertido en Mercadería: Bs {capital:.2f}\n").bold = True
        p_res.add_run(f"Valor Proyectado de Venta: Bs {venta_esp:.2f}").bold = True

        doc.save(ruta)
        messagebox.showinfo("Exportado a Word", f"Reporte listo para imprimir:\n{ruta}")

    def registrar_merma_seleccionada(self):
        sel = self.tree_inv_dueno.selection()
        if not sel:
            return
        try:
            cant = int(self.entry_reponer.get())
            if cant <= 0:
                raise ValueError
        except ValueError:
            return
        vals = self.tree_inv_dueno.item(sel[0], "values")
        motivo = simpledialog.askstring("Merma", f"Motivo de pérdida para {vals[1]}:", parent=self.root)
        if not motivo:
            return
        self.db.registrar_merma(vals[0], cant, motivo.strip(), self.usuario_actual["nombre"])
        self.entry_reponer.delete(0, tk.END)
        self.actualizar_tabla_catalogo()
        self.actualizar_tablas_dueno()

    def actualizar_miniatura_form(self, ruta):
        photo = self.cargar_photo_image(ruta, size=(66, 66))
        if photo:
            self._img_ref_inv = photo
            self.lbl_img_form.config(image=photo, text="")
        else:
            self._img_ref_inv = None
            self.lbl_img_form.config(image="", text="Sin foto")

    def seleccionar_imagen_producto(self):
        ruta = filedialog.askopenfilename(title="Seleccionar imagen", filetypes=[("Imágenes", "*.png *.jpg *.jpeg *.webp")])
        if ruta:
            self.ruta_imagen_form = ruta
            self.actualizar_miniatura_form(ruta)

    def limpiar_formulario_inv(self):
        self.codigo_en_edicion = None
        self.ruta_imagen_form = ""
        self.lbl_titulo_form.config(text="// AGREGAR PRODUCTO")
        for ent in self.entradas_inv.values():
            ent.delete(0, tk.END)
        self.actualizar_miniatura_form("")

    def cargar_producto_para_editar(self):
        sel = self.tree_inv_dueno.selection()
        if not sel:
            return
        prod = self.db.obtener_producto_por_codigo(self.tree_inv_dueno.item(sel[0], "values")[0])
        if not prod:
            return
        self.codigo_en_edicion = prod["codigo"]
        self.ruta_imagen_form = prod["imagen"]
        self.lbl_titulo_form.config(text=f"// EDITANDO: {prod['codigo']}")
        self.entradas_inv["inv_codigo"].delete(0, tk.END)
        self.entradas_inv["inv_codigo"].insert(0, prod["codigo"])
        self.entradas_inv["inv_nombre"].delete(0, tk.END)
        self.entradas_inv["inv_nombre"].insert(0, prod["nombre"])
        self.entradas_inv["inv_costo"].delete(0, tk.END)
        self.entradas_inv["inv_costo"].insert(0, f"{prod['costo']:.2f}")
        self.entradas_inv["inv_precio"].delete(0, tk.END)
        self.entradas_inv["inv_precio"].insert(0, f"{prod['precio']:.2f}")
        self.entradas_inv["inv_stock"].delete(0, tk.END)
        self.entradas_inv["inv_stock"].insert(0, str(prod["stock"]))
        self.combo_cat_inv.set(prod["categoria"])
        self.actualizar_miniatura_form(prod["imagen"])

    def guardar_producto_crud(self):
        codigo = self.entradas_inv["inv_codigo"].get().strip().upper()
        nombre = self.entradas_inv["inv_nombre"].get().strip()
        categoria = self.combo_cat_inv.get()
        if not codigo or not nombre:
            return
        try:
            costo = float(self.entradas_inv["inv_costo"].get() or "0")
            precio = float(self.entradas_inv["inv_precio"].get())
            stock = int(self.entradas_inv["inv_stock"].get())
        except ValueError:
            return
        ruta_guardada = self.ruta_imagen_form
        if ruta_guardada and not ruta_guardada.startswith("imagenes_productos"):
            ruta_guardada = self.db.copiar_imagen_a_proyecto(ruta_guardada, codigo)
        if self.codigo_en_edicion:
            self.db.actualizar_producto(self.codigo_en_edicion, codigo, nombre, categoria, costo, precio, stock, ruta_guardada)
        else:
            self.db.insertar_producto(codigo, nombre, categoria, costo, precio, stock, ruta_guardada)
        self.limpiar_formulario_inv()
        self.actualizar_tabla_catalogo()
        self.actualizar_tablas_dueno()

    def eliminar_producto_seleccionado(self):
        sel = self.tree_inv_dueno.selection()
        if not sel:
            return
        codigo = self.tree_inv_dueno.item(sel[0], "values")[0]
        self.db.eliminar_producto(codigo)
        self.actualizar_tabla_catalogo()
        self.actualizar_tablas_dueno()

    def reponer_stock(self):
        sel = self.tree_inv_dueno.selection()
        if not sel:
            return
        try:
            extra = int(self.entry_reponer.get())
        except ValueError:
            return
        self.db.sumar_stock(self.tree_inv_dueno.item(sel[0], "values")[0], extra)
        self.entry_reponer.delete(0, tk.END)
        self.actualizar_tabla_catalogo()
        self.actualizar_tablas_dueno()

    # ==================== PESTAÑA 3: CAJA Y REPORTES EN WORD Y EXCEL ====================
    def construir_tab_reportes(self, parent):
        card = self.crear_tarjeta_tech(parent, acento=BORDE_TECH, padx=18, pady=14)
        card.pack(fill="both", expand=True)
        panel = card.cuerpo

        cabecera = tk.Frame(panel, bg=BG_PANEL)
        cabecera.pack(fill="x", pady=(0, 8))
        tk.Label(
            cabecera,
            text="// HISTORIAL DE VENTAS, CLIENTES Y ARQUEOS DE CAJA",
            font=("Consolas", 11, "bold"),
            bg=BG_PANEL,
            fg=CIAN_NEON,
        ).pack(side="left")

        self.crear_boton_tech(
            cabecera,
            "📗 Excel Completo (.XLSX)",
            bg=VERDE_COCA,
            fg=BG_OSCURO,
            command=self.exportar_ventas_excel,
            padx=12,
            pady=5,
            font_size=9,
            side="right",
        )
        btn_word = self.crear_boton_tech(
            cabecera,
            "📘 Word Completo (.DOCX)",
            bg=AZUL_NEON,
            fg=BG_OSCURO,
            command=self.exportar_ventas_word,
            padx=12,
            pady=5,
            font_size=9,
            side="right",
        )
        btn_word.pack_configure(padx=(0, 6))

        btn_anular = self.crear_boton_tech(
            cabecera,
            "↩️ Anular Venta",
            bg=ROJO_NEON,
            fg=TEXTO_BLANCO,
            command=self.anular_venta_seleccionada,
            padx=10,
            pady=5,
            font_size=9,
            side="right",
        )
        btn_anular.pack_configure(padx=(0, 6))

        barra_filtros = tk.Frame(panel, bg=BG_PANEL)
        barra_filtros.pack(fill="x", pady=(0, 10))
        self.filtro_fecha_ventas = tk.StringVar(value="HOY_Y_AYER")
        for etiqueta_f, val_f in [
            ("Hoy y Ayer", "HOY_Y_AYER"),
            ("Solo Hoy", "HOY"),
            ("Solo Ayer", "AYER"),
            ("Últimos 7 días", "7_DIAS"),
            ("Este Mes", "ESTE_MES"),
            ("Todas", "TODAS"),
        ]:
            tk.Radiobutton(
                barra_filtros,
                text=etiqueta_f,
                variable=self.filtro_fecha_ventas,
                value=val_f,
                indicatoron=0,
                font=("Segoe UI", 9, "bold"),
                bg=BG_TARJETA,
                fg=TEXTO_BLANCO,
                selectcolor=VERDE_COCA,
                activebackground=VERDE_COCA,
                activeforeground=BG_OSCURO,
                padx=11,
                pady=4,
                relief="flat",
                cursor="hand2",
                command=self.actualizar_tablas_dueno,
            ).pack(side="left", padx=(0, 6))

        self.lbl_resumen_caja = tk.Label(
            panel,
            text="",
            font=("Consolas", 10, "bold"),
            bg=BG_INPUT,
            fg=CIAN_NEON,
            padx=14,
            pady=9,
            highlightbackground=CIAN_NEON,
            highlightthickness=1,
        )
        self.lbl_resumen_caja.pack(fill="x", pady=(0, 10))

        cols = ("id", "fecha", "cliente", "vendedor", "metodo", "total", "ganancia", "estado")
        self.tree_ventas = ttk.Treeview(panel, columns=cols, show="headings", height=10)
        for c, t in zip(
            cols, ["TICKET #", "FECHA Y HORA", "CLIENTE", "OPERADOR", "MÉTODO", "VENTA (Bs)", "GANANCIA", "ESTADO"]
        ):
            self.tree_ventas.heading(c, text=t)
        self.tree_ventas.column("id", width=65, anchor="center")
        self.tree_ventas.column("fecha", width=145, anchor="center")
        self.tree_ventas.column("cliente", width=190)
        self.tree_ventas.column("vendedor", width=140)
        self.tree_ventas.column("metodo", width=80, anchor="center")
        self.tree_ventas.column("total", width=95, anchor="e")
        self.tree_ventas.column("ganancia", width=95, anchor="e")
        self.tree_ventas.column("estado", width=95, anchor="center")
        self.tree_ventas.tag_configure("anulada", foreground=ROJO_NEON)
        self.tree_ventas.pack(fill="both", expand=True)

        self.actualizar_tablas_dueno()

    def exportar_ventas_word(self):
        mapa_etiquetas = {
            "HOY": "Solo Hoy",
            "AYER": "Solo Ayer",
            "HOY_Y_AYER": "Hoy y Ayer (Comparativo)",
            "7_DIAS": "Últimos 7 Días",
            "ESTE_MES": "Este Mes",
            "TODAS": "Historial Completo",
        }
        periodo = self.filtro_fecha_ventas.get()
        etiqueta = mapa_etiquetas.get(periodo, periodo)
        sello = datetime.now().strftime("%Y%m%d_%H%M%S")
        ruta = filedialog.asksaveasfilename(
            title="Guardar Reporte Ejecutivo en Word (.DOCX)",
            initialdir=EXPORT_DIR,
            initialfile=f"Reporte_VerdecitoRV_{periodo}_{sello}.docx",
            defaultextension=".docx",
            filetypes=[("Documento Word", "*.docx")],
        )
        if not ruta:
            return
        generar_reporte_word_completo(
            self.db,
            ruta,
            filtro_periodo=periodo,
            etiqueta_periodo=etiqueta,
            usuario_generador=self.usuario_actual["nombre"],
        )
        messagebox.showinfo("Reporte Word Listo", f"Documento Word completo listo para imprimir:\n{ruta}")

    def exportar_ventas_excel(self):
        mapa_etiquetas = {
            "HOY": "Solo Hoy",
            "AYER": "Solo Ayer",
            "HOY_Y_AYER": "Hoy y Ayer (Comparativo)",
            "7_DIAS": "Últimos 7 Días",
            "ESTE_MES": "Este Mes",
            "TODAS": "Historial Completo",
        }
        periodo = self.filtro_fecha_ventas.get()
        etiqueta = mapa_etiquetas.get(periodo, periodo)
        sello = datetime.now().strftime("%Y%m%d_%H%M%S")
        ruta = filedialog.asksaveasfilename(
            title="Guardar Libro Ejecutivo en Excel (.XLSX)",
            initialdir=EXPORT_DIR,
            initialfile=f"Reporte_VerdecitoRV_{periodo}_{sello}.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Libro de Excel", "*.xlsx")],
        )
        if not ruta:
            return
        generar_reporte_excel_completo(
            self.db,
            ruta,
            filtro_periodo=periodo,
            etiqueta_periodo=etiqueta,
            usuario_generador=self.usuario_actual["nombre"],
        )
        messagebox.showinfo("Reporte Excel Listo", f"Libro Excel de 5 pestañas generado con éxito:\n{ruta}")

    def anular_venta_seleccionada(self):
        sel = self.tree_ventas.selection()
        if not sel:
            return
        vals = self.tree_ventas.item(sel[0], "values")
        venta_id = int(vals[0])
        motivo = simpledialog.askstring("Anular Venta", f"Motivo para anular Ticket #{venta_id:04d}:", parent=self.root)
        if not motivo:
            return
        self.db.anular_venta_y_restaurar_stock(venta_id, motivo.strip())
        self.actualizar_tabla_catalogo()
        self.actualizar_barra_turno_pos()
        self.actualizar_tablas_dueno()
        self.actualizar_estadisticas()

    def actualizar_tablas_dueno(self):
        if hasattr(self, "tree_inv_dueno"):
            for item in self.tree_inv_dueno.get_children():
                self.tree_inv_dueno.delete(item)
            for p in self.db.obtener_productos():
                tags = ("stock_bajo",) if p["stock"] <= 5 else ()
                self.tree_inv_dueno.insert(
                    "",
                    "end",
                    values=(
                        p["codigo"],
                        p["nombre"],
                        p["categoria"],
                        f"{p['costo']:.2f}",
                        f"{p['precio']:.2f}",
                        f"Bs {(p['precio'] - p['costo']):.2f}",
                        p["stock"],
                    ),
                    tags=tags,
                )

        if hasattr(self, "tree_ventas"):
            for item in self.tree_ventas.get_children():
                self.tree_ventas.delete(item)
            periodo = self.filtro_fecha_ventas.get() if hasattr(self, "filtro_fecha_ventas") else "TODAS"
            ventas = self.db.obtener_ventas(filtro_periodo=periodo)
            ing, gan, efec, qr_tot, n_val = 0.0, 0.0, 0.0, 0.0, 0
            for v in ventas:
                est = v.get("estado", "COMPLETADA")
                if est != "ANULADA":
                    n_val += 1
                    ing += v["total"]
                    gan += v.get("ganancia", 0.0)
                    if v.get("metodo_pago") == "QR":
                        qr_tot += v["total"]
                    else:
                        efec += v["total"]
                self.tree_ventas.insert(
                    "",
                    "end",
                    values=(
                        v["id"],
                        formatear_fecha_ui(v["fecha"]),
                        v.get("cliente_nombre", "Cliente General"),
                        v["vendedor"],
                        v.get("metodo_pago", "EFECTIVO"),
                        f"Bs {v['total']:.2f}",
                        f"Bs {v.get('ganancia', 0.0):.2f}",
                        est,
                    ),
                    tags=("anulada",) if est == "ANULADA" else (),
                )
            self.lbl_resumen_caja.config(
                text=f"Ventas ({periodo}): Bs {ing:.2f} | Ganancia Neta: Bs {gan:.2f} | Efectivo: Bs {efec:.2f} | QR: Bs {qr_tot:.2f} ({n_val} tickets)"
            )

    # ==================== PESTAÑA 4: ESTADÍSTICA UNIVERSITARIA Y WORD ====================
    def construir_tab_estadistica(self, parent):
        card_sup = self.crear_tarjeta_tech(parent, acento=BORDE_TECH, padx=16, pady=10)
        card_sup.pack(fill="x", padx=4, pady=(4, 10))
        superior = card_sup.cuerpo

        tk.Label(
            superior,
            text="// ANÁLISIS DE PROBABILIDAD Y ESTADÍSTICA APLICADA",
            font=("Consolas", 11, "bold"),
            bg=BG_PANEL,
            fg=CIAN_NEON,
        ).pack(side="left")

        self.crear_boton_tech(
            superior,
            "📘 Informe Estadístico en Word (.DOCX)",
            bg=AZUL_NEON,
            fg=BG_OSCURO,
            command=self.exportar_estadistica_word,
            padx=14,
            pady=6,
            font_size=9,
            side="right",
        )
        btn_act = self.crear_boton_tech(
            superior,
            "🔄 Recalcular",
            bg=AMBAR_TECH,
            fg=BG_OSCURO,
            command=self.actualizar_estadisticas,
            padx=12,
            pady=6,
            font_size=9,
            side="right",
        )
        btn_act.pack_configure(padx=(0, 8))

        cuerpo = tk.Frame(parent, bg=BG_OSCURO)
        cuerpo.pack(fill="both", expand=True, padx=4)

        card_met = self.crear_tarjeta_tech(cuerpo, acento=BORDE_TECH, padx=14, pady=14)
        card_met.pack(side="left", fill="y", padx=(0, 10))
        card_met.configure(width=415)
        panel_metricas = card_met.cuerpo

        tk.Label(
            panel_metricas,
            text="// 1. ESTADÍSTICA DESCRIPTIVA (TENDENCIA, DISPERSIÓN Y POSICIÓN)",
            font=("Consolas", 9, "bold"),
            bg=BG_PANEL,
            fg=AMBAR_TECH,
        ).pack(anchor="w", pady=(0, 6))

        self.lbl_stats_desc = tk.Label(
            panel_metricas,
            text="",
            font=("Consolas", 9),
            bg=BG_INPUT,
            fg=TEXTO_BLANCO,
            justify="left",
            anchor="nw",
            padx=12,
            pady=10,
            highlightbackground=BORDE_TECH,
            highlightthickness=1,
        )
        self.lbl_stats_desc.pack(fill="x", pady=(0, 12))

        tk.Label(
            panel_metricas,
            text="// 2. DISTRIBUCIÓN DE PROBABILIDAD EMPÍRICA P(X)",
            font=("Consolas", 9, "bold"),
            bg=BG_PANEL,
            fg=CIAN_NEON,
        ).pack(anchor="w", pady=(0, 6))

        self.lbl_probabilidades = tk.Label(
            panel_metricas,
            text="",
            font=("Consolas", 9),
            bg=BG_INPUT,
            fg=TEXTO_BLANCO,
            justify="left",
            anchor="nw",
            padx=12,
            pady=10,
            highlightbackground=BORDE_TECH,
            highlightthickness=1,
        )
        self.lbl_probabilidades.pack(fill="both", expand=True)

        card_graf = self.crear_tarjeta_tech(cuerpo, acento=AZUL_NEON, padx=10, pady=10)
        card_graf.pack(side="right", fill="both", expand=True)
        panel_graficos = card_graf.cuerpo

        dpi_pantalla = int(self.root.winfo_fpixels("1i"))
        dpi_figura = max(90, min(125, dpi_pantalla))
        self.figura = Figure(figsize=(9.5, 5.8), dpi=dpi_figura, facecolor=BG_PANEL)
        self.ax_barras = self.figura.add_subplot(221)
        self.ax_torta = self.figura.add_subplot(222)
        self.ax_hist = self.figura.add_subplot(212)

        self.canvas_graficos = FigureCanvasTkAgg(self.figura, master=panel_graficos)
        self.canvas_graficos.get_tk_widget().pack(fill="both", expand=True)

        self.actualizar_estadisticas()

    def _percentil(self, ordenados, p):
        n = len(ordenados)
        if n == 1:
            return ordenados[0]
        pos = (n - 1) * (p / 100.0)
        izq = int(math.floor(pos))
        der = int(math.ceil(pos))
        if izq == der:
            return ordenados[izq]
        return ordenados[izq] + (ordenados[der] - ordenados[izq]) * (pos - izq)

    def calcular_resumen_estadistico(self):
        montos, top_productos, por_categoria, por_metodo = self.db.obtener_estadisticas_ventas()
        total_unidades = sum(c["unidades"] for c in por_categoria)
        if montos:
            n = len(montos)
            media = sum(montos) / n
            ordenados = sorted(montos)
            mediana = self._percentil(ordenados, 50)
            q1 = self._percentil(ordenados, 25)
            q3 = self._percentil(ordenados, 75)
            iqr = q3 - q1
            minimo = ordenados[0]
            maximo = ordenados[-1]
            rango = maximo - minimo

            conteo_montos = Counter(round(m, 2) for m in montos)
            valor_moda, freq_moda = conteo_montos.most_common(1)[0]
            moda_texto = f"Bs {valor_moda:.2f} ({freq_moda}x)" if freq_moda > 1 else "Amodal (sin repetición)"

            varianza_muestral = sum((x - media) ** 2 for x in montos) / (n - 1) if n > 1 else 0.0
            desv_est = math.sqrt(varianza_muestral)
            cv = (desv_est / media * 100.0) if media > 0 else 0.0

            metricas = {
                "n_ventas": n,
                "media": media,
                "mediana": mediana,
                "moda_texto": moda_texto,
                "varianza": varianza_muestral,
                "desv_est": desv_est,
                "cv": cv,
                "minimo": minimo,
                "maximo": maximo,
                "rango": rango,
                "q1": q1,
                "q3": q3,
                "iqr": iqr,
            }
        else:
            metricas = None
        return montos, top_productos, por_categoria, por_metodo, total_unidades, metricas

    def actualizar_estadisticas(self):
        if not hasattr(self, "canvas_graficos"):
            return
        montos, top_productos, por_categoria, por_metodo, total_unidades, metricas = (
            self.calcular_resumen_estadistico()
        )

        if metricas:
            texto_desc = (
                f"Tamaño muestra (n)  : {metricas['n_ventas']} ventas\n"
                f"Media (x̄)           : Bs {metricas['media']:.2f}\n"
                f"Mediana (Q2)        : Bs {metricas['mediana']:.2f}\n"
                f"Moda (Mo)           : {metricas['moda_texto']}\n"
                f"Varianza (s²)       : {metricas['varianza']:.2f} Bs²\n"
                f"Desv. Estándar (s)  : Bs {metricas['desv_est']:.2f}\n"
                f"Coef. Variación (CV): {metricas['cv']:.1f}%\n"
                f"Rango (Max - Min)   : Bs {metricas['rango']:.2f} [{metricas['minimo']:.2f} - {metricas['maximo']:.2f}]\n"
                f"Cuartiles Q1 / Q3   : Bs {metricas['q1']:.2f} / Bs {metricas['q3']:.2f} (IQR: Bs {metricas['iqr']:.2f})"
            )
        else:
            texto_desc = "Registra al menos 2 ventas en el POS\npara calcular tendencia central,\ndispersión, cuartiles y CV."
        self.lbl_stats_desc.config(text=texto_desc)

        lineas_prob = []
        if total_unidades > 0:
            lineas_prob.append(f"• Por Categoría (N = {total_unidades} und):")
            valor_esperado_cat = 0.0
            for c in por_categoria:
                prob = c["unidades"] / total_unidades
                ingreso_medio_u = c["ingresos"] / c["unidades"]
                valor_esperado_cat += prob * ingreso_medio_u
                lineas_prob.append(f"  P({c['categoria'][:16]:<16}) = {prob*100:5.1f}% ({c['unidades']} und)")
            lineas_prob.append(f"  Valor Esperado E(X) por unidad = Bs {valor_esperado_cat:.2f}\n")

        total_tickets = sum(m["conteo"] for m in por_metodo)
        if total_tickets > 0:
            lineas_prob.append(f"• Por Método de Pago (n = {total_tickets} tickets):")
            for m in por_metodo:
                pm = (m["conteo"] / total_tickets) * 100.0
                lineas_prob.append(f"  P({m['metodo']:<8}) = {pm:5.1f}% ({m['conteo']} tickets)")

        self.lbl_probabilidades.config(
            text="\n".join(lineas_prob) if lineas_prob else "Sin datos de probabilidad aún."
        )

        # Gráfico 1: Barras Top Productos
        self.ax_barras.clear()
        self.ax_barras.set_facecolor(BG_INPUT)
        self.ax_barras.tick_params(colors=TEXTO_BLANCO, labelsize=8)
        self.ax_barras.set_title("Top Productos Vendidos", color=CIAN_NEON, fontsize=9, fontweight="bold")
        if top_productos:
            nombres_cortos = [p[0][:16] + ("…" if len(p[0]) > 16 else "") for p in top_productos[:6]]
            cantidades = [p[1] for p in top_productos[:6]]
            y_pos = list(range(len(nombres_cortos)))
            self.ax_barras.barh(y_pos, cantidades, color=VERDE_CLARO)
            self.ax_barras.set_yticks(y_pos)
            self.ax_barras.set_yticklabels(nombres_cortos, color=TEXTO_BLANCO)
            self.ax_barras.invert_yaxis()

        # Gráfico 2: Torta Categorías
        self.ax_torta.clear()
        self.ax_torta.set_facecolor(BG_PANEL)
        self.ax_torta.set_title("Probabilidad P(Categoría)", color=AMBAR_TECH, fontsize=9, fontweight="bold")
        if por_categoria and total_unidades > 0:
            etiquetas = [c["categoria"] for c in por_categoria]
            valores = [c["unidades"] for c in por_categoria]
            self.ax_torta.pie(
                valores,
                labels=etiquetas,
                autopct="%1.1f%%",
                colors=[VERDE_CLARO, AMBAR_TECH, AZUL_NEON, VIOLETA_TECH][: len(valores)],
                textprops={"color": TEXTO_BLANCO, "fontsize": 8},
            )

        # Gráfico 3: Histograma de Frecuencias con Línea de Media
        self.ax_hist.clear()
        self.ax_hist.set_facecolor(BG_INPUT)
        self.ax_hist.tick_params(colors=TEXTO_BLANCO, labelsize=8)
        self.ax_hist.set_title(
            "Distribución de Frecuencias de Montos de Venta (Bs)", color=AZUL_NEON, fontsize=9, fontweight="bold"
        )
        if montos:
            bins = min(8, max(3, int(math.sqrt(len(montos)))))
            self.ax_hist.hist(montos, bins=bins, color=VIOLETA_TECH, edgecolor=CIAN_NEON, alpha=0.85)
            self.ax_hist.axvline(
                metricas["media"], color=AMBAR_TECH, linestyle="--", linewidth=1.8, label=f"Media x̄ = Bs {metricas['media']:.2f}"
            )
            self.ax_hist.set_xlabel("Monto del Ticket (Bs)", color=TEXTO_GRIS, fontsize=8)
            self.ax_hist.set_ylabel("Frecuencia (fi)", color=TEXTO_GRIS, fontsize=8)
            self.ax_hist.legend(facecolor=BG_PANEL, edgecolor=AMBAR_TECH, labelcolor=TEXTO_BLANCO, fontsize=8)

        self.figura.tight_layout(pad=1.5)
        self.canvas_graficos.draw()

    def exportar_estadistica_word(self):
        montos, top_productos, por_categoria, por_metodo, total_unidades, metricas = (
            self.calcular_resumen_estadistico()
        )
        if not metricas:
            messagebox.showwarning("Sin datos", "Realiza ventas primero para generar el informe estadístico.")
            return

        sello = datetime.now().strftime("%Y%m%d_%H%M%S")
        ruta = filedialog.asksaveasfilename(
            title="Guardar Informe Estadístico en Word (.DOCX)",
            initialdir=EXPORT_DIR,
            initialfile=f"Informe_Estadistica_VerdecitoRV_{sello}.docx",
            defaultextension=".docx",
            filetypes=[("Documento Word", "*.docx")],
        )
        if not ruta:
            return

        doc = Document()
        titulo = doc.add_heading("INFORME DE ESTADÍSTICA DESCRIPTIVA Y PROBABILIDAD APLICADA", level=1)
        titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER

        sub = doc.add_paragraph(
            f"VERDECITO RV • Licorería & Hoja de Coca  |  Fecha: {datetime.now().strftime('%d/%m/%Y %H:%M')}"
        )
        sub.alignment = WD_ALIGN_PARAGRAPH.CENTER

        doc.add_heading("1. Medidas de Tendencia Central, Dispersión y Posición (Montos de Venta)", level=2)
        tabla1 = doc.add_table(rows=1, cols=3)
        tabla1.rows[0].cells[0].text = "Medida Estadística"
        tabla1.rows[0].cells[1].text = "Símbolo / Fórmula"
        tabla1.rows[0].cells[2].text = "Resultado Calculado"

        filas_m = [
            ("Tamaño de la Muestra", "n", f"{metricas['n_ventas']} ventas"),
            ("Media Aritmética", "x̄ = Σxi / n", f"Bs {metricas['media']:.2f}"),
            ("Mediana (Percentil 50)", "Me = Q2", f"Bs {metricas['mediana']:.2f}"),
            ("Moda", "Mo", metricas["moda_texto"]),
            ("Varianza Muestral", "s² = Σ(xi - x̄)² / (n - 1)", f"{metricas['varianza']:.2f} Bs²"),
            ("Desviación Estándar", "s = √s²", f"Bs {metricas['desv_est']:.2f}"),
            ("Coeficiente de Variación", "CV = (s / x̄) × 100%", f"{metricas['cv']:.2f}%"),
            ("Rango Total", "R = Xmax - Xmin", f"Bs {metricas['rango']:.2f} (Mín: {metricas['minimo']:.2f} | Máx: {metricas['maximo']:.2f})"),
            ("Primer y Tercer Cuartil", "Q1 (25%) / Q3 (75%)", f"Q1 = Bs {metricas['q1']:.2f}  |  Q3 = Bs {metricas['q3']:.2f}"),
            ("Rango Intercuartílico", "IQR = Q3 - Q1", f"Bs {metricas['iqr']:.2f}"),
        ]
        for nom, sim, val in filas_m:
            r = tabla1.add_row().cells
            r[0].text = nom
            r[1].text = sim
            r[2].text = val
        estilizar_tabla_word(tabla1)

        doc.add_heading("2. Distribución de Probabilidad Empírica por Categoría P(Ci)", level=2)
        tabla2 = doc.add_table(rows=1, cols=4)
        for i, h in enumerate(["Categoría", "Frecuencia (fi)", "Probabilidad P(Ci)", "Ingresos (Bs)"]):
            tabla2.rows[0].cells[i].text = h

        for c in por_categoria:
            prob = (c["unidades"] / total_unidades * 100.0) if total_unidades > 0 else 0.0
            r = tabla2.add_row().cells
            r[0].text = c["categoria"]
            r[1].text = f"{c['unidades']} und"
            r[2].text = f"{prob:.2f}%"
            r[3].text = f"Bs {c['ingresos']:.2f}"
        estilizar_tabla_word(tabla2)

        doc.add_heading("3. Representación Gráfica (Barras, Circular e Histograma de Frecuencias)", level=2)
        buf_img = io.BytesIO()
        self.figura.savefig(buf_img, format="png", dpi=180, facecolor=BG_PANEL)
        buf_img.seek(0)
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.add_run().add_picture(buf_img, width=Inches(6.3))

        doc.save(ruta)
        messagebox.showinfo("Informe Word Generado", f"Informe listo para abrir en Word e imprimir:\n{ruta}")


if __name__ == "__main__":
    root = tk.Tk()
    app = LicoreriaApp(root)
    root.mainloop()