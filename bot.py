import threading
import time
import customtkinter as ctk
from tkinter import filedialog, messagebox
import pandas as pd
from playwright.sync_api import sync_playwright

# Configuración estética
ctk.set_appearance_mode("System")  # Respeta el modo oscuro/claro de Windows/Mac
ctk.set_default_color_theme("blue")

class AppBotServicio(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Verificador de Servicio Social")
        self.geometry("540x560")
        self.resizable(False, False)
        self.archivo_alumnos = ""

        # Título
        self.lbl_titulo = ctk.CTkLabel(
            self, text="Consulta Automática de Servicio Social",
            font=ctk.CTkFont(size=20, weight="bold")
        )
        self.lbl_titulo.pack(pady=(20, 15))

        # Marco de credenciales
        self.frame_login = ctk.CTkFrame(self)
        self.frame_login.pack(padx=25, pady=5, fill="x")

        self.entry_usuario = ctk.CTkEntry(self.frame_login, placeholder_text="Tu número de cuenta / usuario", width=440)
        self.entry_usuario.pack(pady=(15, 10), padx=20)

        self.entry_pass = ctk.CTkEntry(self.frame_login, placeholder_text="Tu contraseña", show="*", width=440)
        self.entry_pass.pack(pady=(0, 15), padx=20)

        # Selección de archivo
        self.btn_archivo = ctk.CTkButton(
            self, text="Seleccionar lista de alumnos (.txt o .xlsx)",
            command=self.seleccionar_archivo, fg_color="#2b5b84", hover_color="#1e415e"
        )
        self.btn_archivo.pack(pady=(15, 5))

        self.lbl_archivo = ctk.CTkLabel(self, text="Ningún archivo seleccionado", text_color="gray")
        self.lbl_archivo.pack(pady=(0, 10))

        # Botón iniciar
        self.btn_iniciar = ctk.CTkButton(
            self, text="Iniciar Consulta", height=40,
            font=ctk.CTkFont(size=15, weight="bold"),
            command=self.iniciar_hilo_bot
        )
        self.btn_iniciar.pack(pady=10)

        # Barra de progreso
        self.progreso = ctk.CTkProgressBar(self, width=480)
        self.progreso.set(0)
        self.progreso.pack(pady=(10, 5))

        # Consola visual de estado
        self.textbox_log = ctk.CTkTextbox(self, width=480, height=180, state="disabled")
        self.textbox_log.pack(pady=(10, 20))

    def log(self, mensaje):
        self.textbox_log.configure(state="normal")
        self.textbox_log.insert("end", mensaje + "\n")
        self.textbox_log.see("end")
        self.textbox_log.configure(state="disabled")

    def seleccionar_archivo(self):
        ruta = filedialog.askopenfilename(
            title="Selecciona el archivo con números de cuenta",
            filetypes=[("Archivos de texto o Excel", "*.txt *.xlsx")]
        )
        if ruta:
            self.archivo_alumnos = ruta
            nombre_corto = ruta.split("/")[-1]
            self.lbl_archivo.configure(text=f"Archivo: {nombre_corto}", text_color="#2fa572")

    def iniciar_hilo_bot(self):
        if not self.entry_usuario.get() or not self.entry_pass.get():
            messagebox.showwarning("Faltan datos", "Ingresa tu cuenta y contraseña.")
            return
        if not self.archivo_alumnos:
            messagebox.showwarning("Faltan datos", "Selecciona el archivo con las matrículas.")
            return

        # Ejecutar en un hilo separado para que la ventana no se congele
        self.btn_iniciar.configure(state="disabled", text="Consultando...")
        threading.Thread(target=self.ejecutar_bot, daemon=True).start()

    def ejecutar_bot(self):
        usuario = self.entry_usuario.get().strip()
        password = self.entry_pass.get().strip()

        # Leer matrículas desde TXT o Excel (primera columna)
        if self.archivo_alumnos.endswith(".txt"):
            with open(self.archivo_alumnos, "r", encoding="utf-8") as f:
                cuentas = [l.strip() for l in f if l.strip()]
        else:
            df_in = pd.read_excel(self.archivo_alumnos)
            cuentas = df_in.iloc[:, 0].dropna().astype(str).str.strip().tolist()

        total = len(cuentas)
        resultados = []
        self.log(f"Iniciando consulta de {total} alumnos...")

        try:
            with sync_playwright() as p:
                browser = p.chromium.launch(headless=True)
                page = browser.new_page()

                # --- AJUSTA AQUÍ TUS SELECTORES ---
                page.goto("https://portal.tu-escuela.edu.mx/login")
                page.fill("#txtCuenta", usuario)
                page.fill("#txtPassword", password)
                page.click("#btnLogin")
                page.wait_for_load_state("networkidle")

                for idx, cuenta in enumerate(cuentas, start=1):
                    try:
                        page.goto("https://portal.tu-escuela.edu.mx/consulta-alumnos")
                        page.fill("#inputBuscarAlumno", cuenta)
                        page.click("#btnBuscar")
                        page.wait_for_selector("#tablaMaterias", timeout=5000)

                        filas = page.locator("#tablaMaterias tr").all_inner_texts()
                        estatus = "No encontrada"
                        for fila in filas:
                            if "SERVICIO SOCIAL" in fila.upper():
                                estatus = "Acreditada" if ("ACREDITADA" in fila.upper() or "APROBADA" in fila.upper()) else "No acreditada"
                                break

                        resultados.append({"Cuenta": cuenta, "Estatus": estatus})
                        self.log(f"[{idx}/{total}] {cuenta}: {estatus}")
                    except Exception:
                        resultados.append({"Cuenta": cuenta, "Estatus": "Error al consultar"})
                        self.log(f"[{idx}/{total}] {cuenta}: Error de lectura")

                    self.progreso.set(idx / total)
                    time.sleep(0.5)

                browser.close()

            archivo_salida = "Reporte_Servicio_Social.xlsx"
            pd.DataFrame(resultados).to_excel(archivo_salida, index=False)
            self.log(f"\n¡Listo! Guardado en {archivo_salida}")
            messagebox.showinfo("Proceso completado", f"Se generó el archivo:\n{archivo_salida}")

        except Exception as e:
            self.log(f"Error crítico: {e}")
            messagebox.showerror("Error", f"No se pudo completar el proceso:\n{e}")
        finally:
            self.btn_iniciar.configure(state="normal", text="Iniciar Consulta")

if __name__ == "__main__":
    app = AppBotServicio()
    app.mainloop()
    