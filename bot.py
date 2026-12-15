import os
import sys
import threading
import time
import subprocess
import io
import base64
from datetime import datetime

import customtkinter as ctk
from tkinter import filedialog, messagebox
import pandas as pd
try:
    from PIL import Image
except ImportError:  # sin Pillow se muestra un ícono de texto en lugar de la garza
    Image = None
from playwright.sync_api import sync_playwright

ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")

URL_PORTAL = "http://sistemas.uaeh.edu.mx/dce/cons_alum/index.php"
ARCHIVO_SALIDA = "Reporte_Servicio_Social_UAEH.xlsx"

# Paleta institucional UAEH
ROJO_UAEH = "#B91116"      # Pantone 1807 C
NARANJA = "#E24622"        # Pantone Orange 021 C
GUINDA_OSCURO = "#841816"
VINO = "#511013"
DURAZNO = "#F8B688"
NARANJA_2 = "#E8641C"
AMBAR = "#F39200"
GRIS_OSCURO = "#575756"
GRIS = "#9D9D9C"
VERDE = "#2f8f5b"          # solo para indicar "acreditado"

FUENTE = "Helvetica"


def F(**kw):
    """Fuente institucional (Helvetica)."""
    return ctk.CTkFont(family=FUENTE, **kw)


GARZA_B64 = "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"


def cargar_garza(alto):
    if Image is None:
        return None
    try:
        img = Image.open(io.BytesIO(base64.b64decode(GARZA_B64)))
        ancho = round(img.width * alto / img.height)
        return ctk.CTkImage(light_image=img, dark_image=img, size=(ancho, alto))
    except Exception:
        return None


# Fondos de tarjetas (claro, oscuro)
CARD = ("#ffffff", "#2b2b2b")
FONDO = ("#f3f1ee", "#1f1f1f")


def estado_de(fila):
    """Devuelve la etiqueta de estado (con ícono) para una fila de resultados."""
    nombre = str(fila.get("Nombre", ""))
    detalle = str(fila.get("Servicio_Social", ""))
    if nombre == "Error":
        return "⚠ Error"
    if nombre == "No encontrado":
        return "✖ No encontrado"
    if detalle.startswith("Acreditada"):
        return "✔ Acreditado"
    if detalle.startswith("Cursando"):
        return "⏳ Cursando"
    return "✖ No acreditado"


def guardar_reporte(resultados, ruta):
    """Guarda el reporte en Excel con formato institucional UAEH."""
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.chart import PieChart, Reference
    from openpyxl.chart.series import DataPoint

    df = pd.DataFrame(resultados)
    df.insert(2, "Estado", df.apply(estado_de, axis=1))
    df = df.rename(columns={
        "Cuenta": "No. de Cuenta",
        "Nombre": "Nombre del alumno",
        "Servicio_Social": "Detalle de Servicio Social",
    })

    with pd.ExcelWriter(ruta, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Reporte", index=False)
        wb = writer.book
        ws = wb["Reporte"]

        fuente = "Arial"
        borde = Border(*(Side(style="thin", color="D9D9D9"),) * 4)
        relleno_cab = PatternFill("solid", fgColor=ROJO_UAEH.lstrip("#"))
        zebra = PatternFill("solid", fgColor="F7F4F2")
        estilos_estado = {
            "✔ Acreditado": ("DDF2E7", "1E6B43"),
            "⏳ Cursando": ("FDEBCB", "8A5400"),
            "✖ No acreditado": ("EDEDED", "575756"),
            "✖ No encontrado": ("EDEDED", "575756"),
            "⚠ Error": ("F9D5D6", "841816"),
        }

        # Encabezado
        for celda in ws[1]:
            celda.fill = relleno_cab
            celda.font = Font(name=fuente, bold=True, color="FFFFFF", size=11)
            celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            celda.border = borde
        ws.row_dimensions[1].height = 30

        # Cuerpo
        for i, fila in enumerate(ws.iter_rows(min_row=2, max_row=ws.max_row), start=2):
            for celda in fila:
                celda.font = Font(name=fuente, size=10)
                celda.border = borde
                celda.alignment = Alignment(vertical="center", wrap_text=True)
                if i % 2 == 1:
                    celda.fill = zebra
            fila[0].alignment = Alignment(horizontal="center", vertical="center")
            estado = fila[2]
            fondo, texto = estilos_estado.get(estado.value, ("FFFFFF", "000000"))
            estado.fill = PatternFill("solid", fgColor=fondo)
            estado.font = Font(name=fuente, size=10, bold=True, color=texto)
            estado.alignment = Alignment(horizontal="center", vertical="center")

        for col, ancho in zip("ABCD", (16, 42, 20, 58)):
            ws.column_dimensions[col].width = ancho
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        ws.sheet_view.showGridLines = False
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_title_rows = "1:1"

        # ---- Hoja de resumen
        rs = wb.create_sheet("Resumen", 0)
        rs.sheet_view.showGridLines = False
        for col, ancho in zip("ABCD", (30, 14, 14, 14)):
            rs.column_dimensions[col].width = ancho

        for r in range(1, 4):
            for c in range(1, 5):
                rs.cell(row=r, column=c).fill = relleno_cab
        rs.row_dimensions[1].height = 34
        rs.row_dimensions[2].height = 20
        rs.row_dimensions[3].height = 20
        rs["A1"] = "Reporte de Servicio Social"
        rs["A1"].font = Font(name=fuente, size=18, bold=True, color="FFFFFF")
        rs["A1"].alignment = Alignment(vertical="center")
        rs["A2"] = "Universidad Autónoma del Estado de Hidalgo · Oficina de Servicio Social"
        rs["A2"].font = Font(name=fuente, size=10, color=DURAZNO.lstrip("#"))
        rs["A3"] = "Generado: " + datetime.now().strftime("%d/%m/%Y %H:%M")
        rs["A3"].font = Font(name=fuente, size=10, color="FFFFFF")
        for c in range(1, 5):
            rs.cell(row=4, column=c).fill = PatternFill("solid", fgColor=NARANJA.lstrip("#"))
        rs.row_dimensions[4].height = 4

        if Image is not None:
            try:
                from openpyxl.drawing.image import Image as XLImage
                logo = XLImage(io.BytesIO(base64.b64decode(GARZA_B64)))
                logo.height, logo.width = 74, 48
                rs.add_image(logo, "D1")
            except Exception:
                pass

        for c, titulo in enumerate(("Estado", "Alumnos", "%"), start=1):
            celda = rs.cell(row=6, column=c, value=titulo)
            celda.fill = PatternFill("solid", fgColor=GUINDA_OSCURO.lstrip("#"))
            celda.font = Font(name=fuente, bold=True, color="FFFFFF")
            celda.alignment = Alignment(horizontal="center" if c > 1 else "left", vertical="center")
            celda.border = borde

        total = len(df)
        categorias = ["✔ Acreditado", "⏳ Cursando", "✖ No acreditado", "✖ No encontrado", "⚠ Error"]
        for i, cat in enumerate(categorias, start=7):
            n = int((df["Estado"] == cat).sum())
            fondo, texto = estilos_estado[cat]
            valores = (cat, n, (n / total) if total else 0)
            for c, v in enumerate(valores, start=1):
                celda = rs.cell(row=i, column=c, value=v)
                celda.font = Font(name=fuente, size=11, bold=(c == 1), color=texto if c == 1 else "000000")
                celda.border = borde
                celda.alignment = Alignment(horizontal="left" if c == 1 else "center", vertical="center")
                if c == 1:
                    celda.fill = PatternFill("solid", fgColor=fondo)
            rs.cell(row=i, column=3).number_format = "0.0%"
            rs.row_dimensions[i].height = 22

        fila_total = 7 + len(categorias)
        for c, v in enumerate(("TOTAL", total, 1 if total else 0), start=1):
            celda = rs.cell(row=fila_total, column=c, value=v)
            celda.font = Font(name=fuente, size=11, bold=True)
            celda.border = Border(top=Side(style="medium", color=ROJO_UAEH.lstrip("#")))
            celda.alignment = Alignment(horizontal="left" if c == 1 else "center")
        rs.cell(row=fila_total, column=3).number_format = "0%"

        # Gráfica de pastel
        pastel = PieChart()
        pastel.title = "Distribución de estados"
        pastel.add_data(Reference(rs, min_col=2, min_row=6, max_row=6 + len(categorias)), titles_from_data=True)
        pastel.set_categories(Reference(rs, min_col=1, min_row=7, max_row=6 + len(categorias)))
        colores = ["2F8F5B", AMBAR.lstrip("#"), GRIS_OSCURO.lstrip("#"), GRIS.lstrip("#"), ROJO_UAEH.lstrip("#")]
        for idx, color in enumerate(colores):
            punto = DataPoint(idx=idx)
            punto.graphicalProperties.solidFill = color
            pastel.series[0].dPt.append(punto)
        pastel.height, pastel.width = 8, 12
        rs.add_chart(pastel, f"A{fila_total + 2}")

        wb.active = 0


class AppBotUAEH(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Verificador de Servicio Social - UAEH")
        self.geometry("840x780")
        self.minsize(720, 520)
        self.configure(fg_color=FONDO)

        self.archivo_alumnos = ""
        self.ruta_reporte = ""
        self.detener = threading.Event()
        self.contadores = {"ok": 0, "cursando": 0, "pend": 0, "error": 0}

        self._crear_encabezado()
        self._crear_cuerpo()
        self._crear_pie()

    # ------------------------------------------------------------------ UI
    def _crear_encabezado(self):
        header = ctk.CTkFrame(self, fg_color=ROJO_UAEH, corner_radius=0, height=104)
        header.pack(fill="x")
        header.pack_propagate(False)

        self.img_garza = cargar_garza(74)
        if self.img_garza:
            ctk.CTkLabel(header, text="", image=self.img_garza).pack(side="left", padx=(30, 18))
        else:
            ctk.CTkLabel(header, text="🎓", font=F(size=40), text_color="white").pack(side="left", padx=(28, 14))

        textos = ctk.CTkFrame(header, fg_color="transparent")
        textos.pack(side="left", pady=14)

        ctk.CTkLabel(
            textos, text="Universidad Autónoma del Estado de Hidalgo",
            font=F(size=12), text_color=DURAZNO, anchor="w"
        ).pack(anchor="w")
        ctk.CTkLabel(
            textos, text="Verificador de Servicio Social",
            font=F(size=24, weight="bold"), text_color="white", anchor="w"
        ).pack(anchor="w")
        ctk.CTkLabel(
            textos, text="Oficina de Servicio Social  ·  Consulta masiva de acreditación",
            font=F(size=12), text_color=DURAZNO, anchor="w"
        ).pack(anchor="w")

        # Franja dorada
        ctk.CTkFrame(self, fg_color=NARANJA, corner_radius=0, height=5).pack(fill="x")

    def _tarjeta(self, parent, titulo, numero):
        card = ctk.CTkFrame(parent, fg_color=CARD, corner_radius=14)
        card.pack(fill="x", pady=(0, 12))
        encabezado = ctk.CTkFrame(card, fg_color="transparent")
        encabezado.pack(fill="x", padx=18, pady=(14, 4))
        ctk.CTkLabel(
            encabezado, text=str(numero), width=26, height=26, corner_radius=13,
            fg_color=ROJO_UAEH, text_color="white",
            font=F(size=13, weight="bold")
        ).pack(side="left")
        ctk.CTkLabel(
            encabezado, text=titulo, font=F(size=15, weight="bold")
        ).pack(side="left", padx=10)
        return card

    def _crear_cuerpo(self):
        cuerpo = ctk.CTkScrollableFrame(
            self, fg_color="transparent",
            scrollbar_button_color=ROJO_UAEH, scrollbar_button_hover_color=GUINDA_OSCURO
        )
        cuerpo.pack(fill="both", expand=True, padx=24, pady=(16, 6))

        # --- 1. Credenciales
        card1 = self._tarjeta(cuerpo, "🔐  Acceso al portal", 1)
        fila = ctk.CTkFrame(card1, fg_color="transparent")
        fila.pack(fill="x", padx=18, pady=(4, 4))
        fila.grid_columnconfigure((0, 1), weight=1, uniform="cred")

        self.entry_usuario = ctk.CTkEntry(
            fila, placeholder_text="👤  Usuario (ej. 4091)", height=38
        )
        self.entry_usuario.grid(row=0, column=0, sticky="ew", padx=(0, 6))

        self.entry_pass = ctk.CTkEntry(
            fila, placeholder_text="🔒  Contraseña", show="*", height=38
        )
        self.entry_pass.grid(row=0, column=1, sticky="ew", padx=(6, 0))

        self.var_ver_pass = ctk.BooleanVar(value=False)
        ctk.CTkCheckBox(
            card1, text="👁  Mostrar contraseña", variable=self.var_ver_pass,
            command=self._toggle_pass, checkbox_width=18, checkbox_height=18,
            fg_color=ROJO_UAEH, hover_color=GUINDA_OSCURO,
            font=F(size=12)
        ).pack(anchor="w", padx=20, pady=(6, 14))

        # --- 2. Archivo y opciones
        card2 = self._tarjeta(cuerpo, "📋  Lista de alumnos", 2)
        fila2 = ctk.CTkFrame(card2, fg_color="transparent")
        fila2.pack(fill="x", padx=18, pady=(4, 4))

        self.btn_archivo = ctk.CTkButton(
            fila2, text="📂  Seleccionar archivo (.txt / .xlsx)", height=38,
            fg_color=ROJO_UAEH, hover_color=GUINDA_OSCURO,
            command=self.seleccionar_archivo
        )
        self.btn_archivo.pack(side="left")

        self.lbl_archivo = ctk.CTkLabel(
            fila2, text="Ningún archivo seleccionado", text_color=GRIS_OSCURO, anchor="w"
        )
        self.lbl_archivo.pack(side="left", padx=14, fill="x", expand=True)

        self.var_visible = ctk.BooleanVar(value=True)
        ctk.CTkSwitch(
            card2, text="🌐  Mostrar ventana del navegador mientras consulta",
            variable=self.var_visible, progress_color=VERDE,
            font=F(size=12)
        ).pack(anchor="w", padx=20, pady=(8, 14))

        # --- 3. Ejecución
        card3 = self._tarjeta(cuerpo, "🔎  Consulta", 3)

        botones = ctk.CTkFrame(card3, fg_color="transparent")
        botones.pack(fill="x", padx=18, pady=(4, 8))
        botones.grid_columnconfigure(0, weight=1)

        self.btn_iniciar = ctk.CTkButton(
            botones, text="▶  Iniciar consulta", height=44,
            font=F(size=15, weight="bold"),
            fg_color=NARANJA, hover_color=NARANJA_2, text_color="white",
            command=self.iniciar_hilo_bot
        )
        self.btn_iniciar.grid(row=0, column=0, sticky="ew")

        self.btn_detener = ctk.CTkButton(
            botones, text="⏹  Detener", height=44, width=110, state="disabled",
            fg_color=GRIS_OSCURO, hover_color=VINO, command=self.detener_bot
        )
        self.btn_detener.grid(row=0, column=1, padx=(8, 0))

        self.btn_abrir = ctk.CTkButton(
            botones, text="📊  Abrir reporte", height=44, width=140, state="disabled",
            fg_color="transparent", border_width=2, border_color=ROJO_UAEH,
            text_color=(ROJO_UAEH, DURAZNO), hover_color=("#fbe9dc", "#3a2530"),
            command=self.abrir_reporte
        )
        self.btn_abrir.grid(row=0, column=2, padx=(8, 0))

        # Progreso
        prog = ctk.CTkFrame(card3, fg_color="transparent")
        prog.pack(fill="x", padx=18, pady=(2, 6))
        self.progreso = ctk.CTkProgressBar(prog, height=12, progress_color=ROJO_UAEH)
        self.progreso.set(0)
        self.progreso.pack(side="left", fill="x", expand=True)
        self.lbl_progreso = ctk.CTkLabel(
            prog, text="0 / 0  (0%)", width=110, font=F(size=12)
        )
        self.lbl_progreso.pack(side="left", padx=(10, 0))

        # Tarjetas de resumen
        stats = ctk.CTkFrame(card3, fg_color="transparent")
        stats.pack(fill="x", padx=18, pady=(4, 8))
        stats.grid_columnconfigure((0, 1, 2, 3), weight=1, uniform="stat")
        self.lbl_stats = {}
        definiciones = [
            ("ok", "✔  Acreditados", VERDE),
            ("cursando", "⏳  Cursando", AMBAR),
            ("pend", "✖  No acreditados", GRIS_OSCURO),
            ("error", "⚠  Errores", ROJO_UAEH),
        ]
        for col, (clave, titulo, color) in enumerate(definiciones):
            caja = ctk.CTkFrame(
                stats, fg_color=("#f5f3f0", "#353535"), corner_radius=10
            )
            caja.grid(row=0, column=col, sticky="ew", padx=4)
            lbl = ctk.CTkLabel(
                caja, text="0", text_color=color,
                font=F(size=24, weight="bold")
            )
            lbl.pack(pady=(8, 0))
            ctk.CTkLabel(
                caja, text=titulo, font=F(size=11), text_color=GRIS
            ).pack(pady=(0, 8))
            self.lbl_stats[clave] = lbl

        # Bitácora
        ctk.CTkLabel(
            card3, text="📝  Bitácora", font=F(size=12, weight="bold"),
            text_color=GRIS
        ).pack(anchor="w", padx=20, pady=(4, 2))
        self.textbox_log = ctk.CTkTextbox(
            card3, height=210, state="disabled", corner_radius=8,
            font=F(size=12)
        )
        self.textbox_log.pack(fill="both", expand=True, padx=18, pady=(0, 16))

        tb = self.textbox_log._textbox
        tb.tag_config("ok", foreground=VERDE)
        tb.tag_config("cursando", foreground=AMBAR)
        tb.tag_config("pend", foreground=GRIS)
        tb.tag_config("error", foreground=ROJO_UAEH if ctk.get_appearance_mode() == "Light" else "#ff5a5f")
        tb.tag_config("info", foreground=ROJO_UAEH if ctk.get_appearance_mode() == "Light" else DURAZNO)
        tb.tag_config("hora", foreground=GRIS)

        self.log("Listo. Ingresa tus credenciales y selecciona la lista de alumnos.", "info")

    def _crear_pie(self):
        ctk.CTkLabel(
            self, text="🏛  Oficina de Servicio Social · UAEH",
            font=F(size=11), text_color=GRIS
        ).pack(pady=(0, 8))

    # ----------------------------------------------------- Helpers de UI
    def _ui(self, fn, *args, **kwargs):
        """Ejecuta un cambio de interfaz de forma segura desde otro hilo."""
        self.after(0, lambda: fn(*args, **kwargs))

    def _toggle_pass(self):
        self.entry_pass.configure(show="" if self.var_ver_pass.get() else "*")

    def log(self, mensaje, nivel="info"):
        self._ui(self._log_ui, mensaje, nivel)

    def _log_ui(self, mensaje, nivel):
        tb = self.textbox_log._textbox
        self.textbox_log.configure(state="normal")
        tb.insert("end", datetime.now().strftime("%H:%M:%S  "), "hora")
        icono = {"ok": "✔", "cursando": "⏳", "pend": "✖", "error": "⚠", "info": "ℹ"}.get(nivel, "•")
        tb.insert("end", f"{icono}  {mensaje}\n", nivel)
        tb.see("end")
        self.textbox_log.configure(state="disabled")

    def actualizar_progreso(self, idx, total):
        frac = idx / total if total else 0
        self._ui(self.progreso.set, frac)
        self._ui(self.lbl_progreso.configure, text=f"{idx} / {total}  ({int(frac * 100)}%)")

    def sumar(self, clave):
        self.contadores[clave] += 1
        self._ui(self.lbl_stats[clave].configure, text=str(self.contadores[clave]))

    def reiniciar_contadores(self):
        for k in self.contadores:
            self.contadores[k] = 0
            self.lbl_stats[k].configure(text="0")
        self.progreso.set(0)
        self.lbl_progreso.configure(text="0 / 0  (0%)")

    @staticmethod
    def clasificar(estatus):
        if estatus.startswith("Acreditada"):
            return "ok"
        if estatus.startswith("Cursando"):
            return "cursando"
        return "pend"

    # ----------------------------------------------------------- Acciones
    def seleccionar_archivo(self):
        ruta = filedialog.askopenfilename(
            title="Selecciona el archivo con números de cuenta",
            filetypes=[("Archivos de texto o Excel", "*.txt *.xlsx")]
        )
        if ruta:
            self.archivo_alumnos = ruta
            nombre_corto = os.path.basename(ruta)
            self.lbl_archivo.configure(text=f"✔  {nombre_corto}", text_color=VERDE)

    def iniciar_hilo_bot(self):
        if not self.entry_usuario.get() or not self.entry_pass.get():
            messagebox.showwarning("Faltan datos", "Ingresa el usuario y la contraseña del portal.")
            return
        if not self.archivo_alumnos:
            messagebox.showwarning("Faltan datos", "Selecciona el archivo con los números de cuenta.")
            return

        self.detener.clear()
        self.reiniciar_contadores()
        self.btn_iniciar.configure(state="disabled", text="Consultando...")
        self.btn_detener.configure(state="normal")
        self.btn_abrir.configure(state="disabled")
        threading.Thread(target=self.ejecutar_bot, daemon=True).start()

    def detener_bot(self):
        self.detener.set()
        self.btn_detener.configure(state="disabled")
        self.log("Deteniendo después del alumno actual...", "cursando")

    def abrir_reporte(self):
        if not self.ruta_reporte or not os.path.exists(self.ruta_reporte):
            messagebox.showwarning("Sin reporte", "Aún no hay un reporte generado.")
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(self.ruta_reporte)
            elif sys.platform == "darwin":
                subprocess.run(["open", self.ruta_reporte])
            else:
                subprocess.run(["xdg-open", self.ruta_reporte])
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo abrir el reporte:\n{e}")

    # ---------------------------------------------------------- Lógica bot
    def buscar_contexto_con_texto(self, page, texto):
        """Busca si el elemento está en la página principal o dentro de algún <frame>."""
        if page.locator(f"text={texto}").count() > 0:
            return page
        for frame in page.frames:
            try:
                if frame.locator(f"text={texto}").count() > 0:
                    return frame
            except Exception:
                continue
        return page

    def ejecutar_bot(self):
        usuario = self.entry_usuario.get().strip()
        password = self.entry_pass.get().strip()

        try:
            if self.archivo_alumnos.endswith(".txt"):
                with open(self.archivo_alumnos, "r", encoding="utf-8") as f:
                    cuentas = [l.strip() for l in f if l.strip()]
            else:
                df_in = pd.read_excel(self.archivo_alumnos)
                cuentas = df_in.iloc[:, 0].dropna().astype(str).str.strip().tolist()
        except Exception as e:
            self.log(f"No se pudo leer el archivo: {e}", "error")
            self._ui(messagebox.showerror, "Error", f"No se pudo leer el archivo:\n{e}")
            self._ui(self._restaurar_botones)
            return

        total = len(cuentas)
        resultados = []
        self.log(f"Iniciando consulta de {total} alumnos...", "info")
        self.actualizar_progreso(0, total)

        try:
            with sync_playwright() as p:
                browser = p.chromium.launch(headless=not self.var_visible.get())
                page = browser.new_page()

                # 1. Iniciar sesión
                page.goto(URL_PORTAL, wait_until="domcontentloaded")
                page.locator("input[type='text']:visible").first.fill(usuario)
                page.locator("input[type='password']:visible").first.fill(password)
                page.locator("input[type='submit']:visible, button[type='submit']:visible, input[type='button']:visible").first.click()
                page.wait_for_load_state("networkidle")

                for idx, cuenta in enumerate(cuentas, start=1):
                    if self.detener.is_set():
                        self.log("Consulta detenida por el usuario.", "cursando")
                        break

                    try:
                        # Verificar si estamos en el formulario de búsqueda; si no, regresar
                        ctx_busqueda = self.buscar_contexto_con_texto(page, "No. de Cuenta:")
                        if ctx_busqueda.locator("text=No. de Cuenta:").count() == 0:
                            ctx_regresar = self.buscar_contexto_con_texto(page, "CONSULTAR DATOS DEL ALUMNO")
                            btn_regresar = ctx_regresar.locator("a:has-text('CONSULTAR DATOS DEL ALUMNO')").first
                            if btn_regresar.count() > 0:
                                btn_regresar.click()
                                page.wait_for_load_state("networkidle")
                            else:
                                page.goto(URL_PORTAL, wait_until="networkidle")
                            ctx_busqueda = self.buscar_contexto_con_texto(page, "No. de Cuenta:")

                        # 2. Llenar el primer campo de texto visible ("No. de Cuenta:")
                        inputs_visibles = ctx_busqueda.locator("input[type='text']:visible")
                        inputs_visibles.first.fill("")
                        inputs_visibles.first.fill(cuenta)

                        # Clic en "Consultar"
                        ctx_busqueda.locator("input[value*='Consultar']:visible, button:has-text('Consultar'):visible").first.click()
                        page.wait_for_load_state("networkidle")

                        # 3. Revisar radio buttons (Bachillerato vs Licenciatura)
                        ctx_res = self.buscar_contexto_con_texto(page, "Ver información")
                        radios = ctx_res.locator("input[type='radio']:visible")
                        cantidad_radios = radios.count()

                        if cantidad_radios == 0:
                            resultados.append({"Cuenta": cuenta, "Nombre": "No encontrado", "Servicio_Social": "Sin registros"})
                            self.log(f"[{idx}/{total}] {cuenta}: No encontrado", "pend")
                            self.sumar("pend")
                            self.actualizar_progreso(idx, total)
                            continue

                        # Marcar el último radio button (Licenciatura)
                        radios.last.check()

                        # Clic en "Ver información"
                        ctx_res.locator("input[value*='Ver información']:visible, button:has-text('Ver información'):visible").first.click()
                        page.wait_for_load_state("networkidle")

                        # Extraer nombre del alumno
                        ctx_ficha = self.buscar_contexto_con_texto(page, "Alumno(a):")
                        nombre_alumno = "Desconocido"
                        for linea in ctx_ficha.inner_text("body").splitlines():
                            if "Alumno(a):" in linea:
                                nombre_alumno = linea.replace("Alumno(a):", "").strip()
                                break

                        # 4. Clic en "HISTORIAL"
                        ctx_menu = self.buscar_contexto_con_texto(page, "HISTORIAL")
                        ctx_menu.locator("a:has-text('HISTORIAL')").first.click()
                        page.wait_for_load_state("networkidle")

                        ctx_hist = self.buscar_contexto_con_texto(page, "Alumno(a):")
                        estatus_ss = None

                        for fila in ctx_hist.locator("tr").all():
                            celdas = [c.strip() for c in fila.locator("td").all_inner_texts()]
                            if any("SERVICIO SOCIAL" in c.upper() for c in celdas):
                                if "A" in celdas:
                                    estatus_ss = "Acreditada (A)"
                                else:
                                    estatus_ss = f"En historial sin A ({' | '.join([c for c in celdas if c])})"
                                break

                        # 5. Si no está en HISTORIAL, revisar CARGA ACADÉMICA
                        if estatus_ss is None:
                            ctx_menu = self.buscar_contexto_con_texto(page, "CARGA ACADÉMICA")
                            ctx_menu.locator("a:has-text('CARGA ACADÉMICA')").first.click()
                            page.wait_for_load_state("networkidle")

                            ctx_carga = self.buscar_contexto_con_texto(page, "Oferta")
                            encontrada_en_carga = False

                            for fila in ctx_carga.locator("tr").all():
                                celdas = [c.strip() for c in fila.locator("td").all_inner_texts()]
                                if celdas and "SERVICIO SOCIAL" in celdas[0].upper():
                                    encontrada_en_carga = True
                                    break

                            if encontrada_en_carga:
                                estatus_ss = "Cursando (En Carga Académica)"
                            else:
                                estatus_ss = "No acreditada / No inscrita"

                        resultados.append({
                            "Cuenta": cuenta,
                            "Nombre": nombre_alumno,
                            "Servicio_Social": estatus_ss
                        })
                        clase = self.clasificar(estatus_ss)
                        self.log(f"[{idx}/{total}] {cuenta} - {nombre_alumno}: {estatus_ss}", clase)
                        self.sumar(clase)

                        # Regresar a "CONSULTAR DATOS DEL ALUMNO"
                        ctx_regresar = self.buscar_contexto_con_texto(page, "CONSULTAR DATOS DEL ALUMNO")
                        link_regresar = ctx_regresar.locator("a:has-text('CONSULTAR DATOS DEL ALUMNO')").first
                        if link_regresar.count() > 0:
                            link_regresar.click()
                            page.wait_for_load_state("networkidle")

                    except Exception as err_alumno:
                        msg_corto = str(err_alumno).splitlines()[0]
                        resultados.append({
                            "Cuenta": cuenta,
                            "Nombre": "Error",
                            "Servicio_Social": msg_corto
                        })
                        self.log(f"[{idx}/{total}] {cuenta}: ERROR -> {msg_corto}", "error")
                        self.sumar("error")

                    self.actualizar_progreso(idx, total)
                    time.sleep(0.4)

                browser.close()

            if resultados:
                self.ruta_reporte = os.path.abspath(ARCHIVO_SALIDA)
                guardar_reporte(resultados, self.ruta_reporte)
                self.log(f"¡Proceso terminado! Guardado en: {self.ruta_reporte}", "info")
                self._ui(self.btn_abrir.configure, state="normal")
                self._ui(messagebox.showinfo, "Completado",
                         f"Consulta finalizada.\nArchivo: {self.ruta_reporte}")
            else:
                self.log("No se generaron resultados.", "pend")

        except Exception as e:
            self.log(f"Error crítico: {e}", "error")
            self._ui(messagebox.showerror, "Error", f"Ocurrió un error general:\n{e}")
        finally:
            self._ui(self._restaurar_botones)

    def _restaurar_botones(self):
        self.btn_iniciar.configure(state="normal", text="▶  Iniciar consulta")
        self.btn_detener.configure(state="disabled")


if __name__ == "__main__":
    app = AppBotUAEH()
    app.mainloop()