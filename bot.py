import threading
import time
import customtkinter as ctk
from tkinter import filedialog, messagebox
import pandas as pd
from playwright.sync_api import sync_playwright

ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")

URL_PORTAL = "http://sistemas.uaeh.edu.mx/dce/cons_alum/index.php"

class AppBotUAEH(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Verificador de Servicio Social - UAEH")
        self.geometry("560x600")
        self.resizable(False, False)
        self.archivo_alumnos = ""

        # Título
        self.lbl_titulo = ctk.CTkLabel(
            self, text="Consulta de Servicio Social (UAEH)",
            font=ctk.CTkFont(size=20, weight="bold")
        )
        self.lbl_titulo.pack(pady=(20, 15))

        # Marco de credenciales
        self.frame_login = ctk.CTkFrame(self)
        self.frame_login.pack(padx=25, pady=5, fill="x")

        self.entry_usuario = ctk.CTkEntry(self.frame_login, placeholder_text="Usuario (ej. 4091)", width=460)
        self.entry_usuario.pack(pady=(15, 10), padx=20)

        self.entry_pass = ctk.CTkEntry(self.frame_login, placeholder_text="Contraseña", show="*", width=460)
        self.entry_pass.pack(pady=(0, 15), padx=20)

        # Opción para ver el navegador mientras trabaja
        self.var_visible = ctk.BooleanVar(value=False)
        self.chk_visible = ctk.CTkCheckBox(
            self, text="Mostrar ventana del navegador mientras consulta",
            variable=self.var_visible
        )
        self.chk_visible.pack(pady=(8, 8))

        # Selección de archivo
        self.btn_archivo = ctk.CTkButton(
            self, text="Seleccionar lista de No. de Cuenta (.txt o .xlsx)",
            command=self.seleccionar_archivo, fg_color="#8a1538", hover_color="#630f28"
        )
        self.btn_archivo.pack(pady=(8, 5))

        self.lbl_archivo = ctk.CTkLabel(self, text="Ningún archivo seleccionado", text_color="gray")
        self.lbl_archivo.pack(pady=(0, 10))

        # Botón iniciar
        self.btn_iniciar = ctk.CTkButton(
            self, text="Iniciar Consulta", height=40,
            font=ctk.CTkFont(size=15, weight="bold"),
            command=self.iniciar_hilo_bot
        )
        self.btn_iniciar.pack(pady=8)

        # Barra de progreso
        self.progreso = ctk.CTkProgressBar(self, width=500)
        self.progreso.set(0)
        self.progreso.pack(pady=(10, 5))

        # Consola visual
        self.textbox_log = ctk.CTkTextbox(self, width=500, height=180, state="disabled")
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
            nombre_corto = ruta.split("/")[-1].split("\\")[-1]
            self.lbl_archivo.configure(text=f"Archivo: {nombre_corto}", text_color="#2fa572")

    def iniciar_hilo_bot(self):
        if not self.entry_usuario.get() or not self.entry_pass.get():
            messagebox.showwarning("Faltan datos", "Ingresa el usuario y la contraseña del portal.")
            return
        if not self.archivo_alumnos:
            messagebox.showwarning("Faltan datos", "Selecciona el archivo con los números de cuenta.")
            return

        self.btn_iniciar.configure(state="disabled", text="Consultando...")
        threading.Thread(target=self.ejecutar_bot, daemon=True).start()

    def ejecutar_bot(self):
        usuario = self.entry_usuario.get().strip()
        password = self.entry_pass.get().strip()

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
                browser = p.chromium.launch(headless=not self.var_visible.get())
                page = browser.new_page()

                # 1. Iniciar sesión en el portal UAEH
                page.goto(URL_PORTAL)
                page.locator("input[type='text']").first.fill(usuario)
                page.locator("input[type='password']").first.fill(password)
                page.locator("input[type='submit'], button[type='submit'], input[type='button']").first.click()
                page.wait_for_load_state("networkidle")

                for idx, cuenta in enumerate(cuentas, start=1):
                    try:
                        # Asegurar que estamos en "Consulta de datos del alumno"
                        if not page.locator("text=No. de Cuenta:").is_visible():
                            link_regresar = page.locator("a:has-text('CONSULTAR DATOS DEL ALUMNO')")
                            if link_regresar.count() > 0:
                                link_regresar.first.click()
                                page.wait_for_load_state("networkidle")
                            else:
                                page.goto(URL_PORTAL)
                                page.wait_for_load_state("networkidle")

                        # 2. Llenar el campo "No. de Cuenta:" y consultar
                        campo_cuenta = page.locator("tr:has-text('No. de Cuenta:') input[type='text']")
                        campo_cuenta.fill("")
                        campo_cuenta.fill(cuenta)

                        page.locator("input[value='Consultar'], button:has-text('Consultar')").click()
                        page.wait_for_load_state("networkidle")

                        # 3. Seleccionar Licenciatura si hay más de una opción
                        radios = page.locator("input[type='radio']")
                        cantidad_radios = radios.count()

                        if cantidad_radios == 0:
                            resultados.append({"Cuenta": cuenta, "Nombre": "No encontrado", "Servicio_Social": "Sin registros"})
                            self.log(f"[{idx}/{total}] {cuenta}: No encontrado")
                            self.progreso.set(idx / total)
                            continue

                        if cantidad_radios > 1:
                            radios.last.check()
                        else:
                            radios.first.check()

                        page.locator("input[value='Ver información'], button:has-text('Ver información')").click()
                        page.wait_for_load_state("networkidle")

                        # Extraer nombre del alumno
                        nombre_alumno = "Desconocido"
                        texto_pagina = page.inner_text("body")
                        for linea in texto_pagina.splitlines():
                            if "Alumno(a):" in linea:
                                nombre_alumno = linea.replace("Alumno(a):", "").strip()
                                break

                        # 4. Revisar primero en HISTORIAL
                        page.locator("a:has-text('HISTORIAL'), td:has-text('HISTORIAL')").first.click()
                        page.wait_for_load_state("networkidle")

                        estatus_ss = None
                        filas_historial = page.locator("tr").all()

                        for fila in filas_historial:
                            celdas = [c.strip() for c in fila.locator("td").all_inner_texts()]
                            fila_unida = " ".join(celdas).upper()
                            if "SERVICIO SOCIAL" in fila_unida:
                                if "A" in celdas:
                                    estatus_ss = "Acreditada (A)"
                                else:
                                    estatus_ss = f"En historial sin acreditar ({' | '.join(celdas)})"
                                break

                        # 5. Si NO se encontró en HISTORIAL, buscar en CARGA ACADÉMICA
                        if estatus_ss is None:
                            page.locator("a:has-text('CARGA ACADÉMICA'), td:has-text('CARGA ACADÉMICA')").first.click()
                            page.wait_for_load_state("networkidle")

                            filas_carga = page.locator("tr").all()
                            encontrada_en_carga = False

                            for fila in filas_carga:
                                celdas = [c.strip() for c in fila.locator("td").all_inner_texts()]
                                # La primera columna corresponde a "Oferta"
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
                        self.log(f"[{idx}/{total}] {cuenta} - {nombre_alumno}: {estatus_ss}")

                        # Regresar a "CONSULTAR DATOS DEL ALUMNO"
                        link_regresar = page.locator("a:has-text('CONSULTAR DATOS DEL ALUMNO')")
                        if link_regresar.count() > 0:
                            link_regresar.first.click()
                            page.wait_for_load_state("networkidle")

                    except Exception as err_alumno:
                        resultados.append({
                            "Cuenta": cuenta,
                            "Nombre": "Error",
                            "Servicio_Social": f"Error: {err_alumno}"
                        })
                        self.log(f"[{idx}/{total}] {cuenta}: Error al procesar")

                    self.progreso.set(idx / total)
                    time.sleep(0.5)

                browser.close()

            archivo_salida = "Reporte_Servicio_Social_UAEH.xlsx"
            pd.DataFrame(resultados).to_excel(archivo_salida, index=False)
            self.log(f"\n¡Proceso terminado! Archivo guardado: {archivo_salida}")
            messagebox.showinfo("Completado", f"Consulta finalizada.\nSe guardó el archivo:\n{archivo_salida}")

        except Exception as e:
            self.log(f"Error crítico: {e}")
            messagebox.showerror("Error", f"Ocurrió un error general:\n{e}")
        finally:
            self.btn_iniciar.configure(state="normal", text="Iniciar Consulta")

if __name__ == "__main__":
    app = AppBotUAEH()
    app.mainloop()