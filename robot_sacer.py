import os
import re
import threading
import time
from datetime import datetime
from tkinter import filedialog, messagebox, ttk

import customtkinter as ctk
import openpyxl
import pandas as pd
from playwright.sync_api import sync_playwright

URL_LOGIN = "https://appsceai.com/sacer3/public/auth/login"
URL_PAZ_Y_SALVOS = "https://appsceai.com/sacer3/public/paz_y_salvos"

# Configuración fija del Excel (índice base 0)
COL_DOC_IDX = 2   # Columna C (A=0, B=1, C=2)
FILA_INICIO = 4   # Empieza en C4
MAX_COLS_LEER = 25

ctk.set_appearance_mode("System")
ctk.set_default_color_theme("blue")


class RobotSacerApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("Robot SACER - Validación Paz y Salvos")
        self.geometry("860x720")
        self.minsize(820, 680)

        self.registros = []
        self.ruta_excel = ""
        self.stop_event = threading.Event()
        self.en_ejecucion = False

        self._construir_interfaz()

    def _construir_interfaz(self):
        ctk.CTkLabel(
            self,
            text="Robot SACER - Verificación de Paz y Salvos",
            font=ctk.CTkFont(size=20, weight="bold"),
        ).pack(pady=(14, 8))

        # --- 1. Credenciales ---
        frame_cred = ctk.CTkFrame(self)
        frame_cred.pack(fill="x", padx=20, pady=5)

        ctk.CTkLabel(frame_cred, text="Usuario SACER:").grid(
            row=0, column=0, padx=10, pady=10, sticky="w"
        )
        self.entry_usuario = ctk.CTkEntry(
            frame_cred, width=190, placeholder_text="Documento / Usuario"
        )
        self.entry_usuario.grid(row=0, column=1, padx=5, pady=10)

        ctk.CTkLabel(frame_cred, text="Contraseña:").grid(
            row=0, column=2, padx=(20, 10), pady=10, sticky="w"
        )
        self.entry_password = ctk.CTkEntry(
            frame_cred, width=190, show="*", placeholder_text="Contraseña"
        )
        self.entry_password.grid(row=0, column=3, padx=5, pady=10)

        ctk.CTkLabel(frame_cred, text="Opción Bienestar:").grid(
            row=1, column=0, padx=10, pady=(0, 10), sticky="w"
        )
        self.entry_opcion = ctk.CTkEntry(frame_cred, width=80)
        self.entry_opcion.insert(0, "1")
        self.entry_opcion.grid(row=1, column=1, padx=5, pady=(0, 10), sticky="w")

        self.chk_headless = ctk.CTkCheckBox(
            frame_cred, text="Ejecutar Chrome oculto (segundo plano)"
        )
        self.chk_headless.grid(
            row=1, column=2, columnspan=2, padx=20, pady=(0, 10), sticky="w"
        )

        # --- 2. Carga rápida de Excel y resumen ---
        frame_excel = ctk.CTkFrame(self)
        frame_excel.pack(fill="x", padx=20, pady=5)

        self.btn_cargar = ctk.CTkButton(
            frame_excel,
            text="Cargar archivo Excel",
            command=self.cargar_excel,
            width=190,
            height=38,
            font=ctk.CTkFont(size=13, weight="bold"),
        )
        self.btn_cargar.pack(side="left", padx=12, pady=12)

        frame_info = ctk.CTkFrame(frame_excel, fg_color="transparent")
        frame_info.pack(side="left", fill="x", expand=True, padx=10, pady=8)

        self.lbl_contador = ctk.CTkLabel(
            frame_info,
            text="Aprendices cargados para validar: 0",
            font=ctk.CTkFont(size=16, weight="bold"),
            anchor="w",
        )
        self.lbl_contador.pack(fill="x")

        self.lbl_archivo = ctk.CTkLabel(
            frame_info,
            text="Carga tu Excel (el documento se leerá automáticamente desde C4).",
            font=ctk.CTkFont(size=12),
            text_color=("gray35", "gray70"),
            anchor="w",
        )
        self.lbl_archivo.pack(fill="x")

        # --- 3. Botones de acción y barra de progreso ---
        frame_ctrl = ctk.CTkFrame(self)
        frame_ctrl.pack(fill="x", padx=20, pady=5)

        self.btn_iniciar = ctk.CTkButton(
            frame_ctrl,
            text="Iniciar proceso en Chrome",
            command=self.iniciar_proceso,
            fg_color="#1f8b4c",
            hover_color="#176939",
            width=230,
            height=40,
            font=ctk.CTkFont(size=14, weight="bold"),
            state="disabled",
        )
        self.btn_iniciar.pack(side="left", padx=12, pady=10)

        self.btn_detener = ctk.CTkButton(
            frame_ctrl,
            text="Detener",
            command=self.detener_proceso,
            fg_color="#c0392b",
            hover_color="#962d22",
            state="disabled",
            width=120,
            height=40,
        )
        self.btn_detener.pack(side="left", padx=5, pady=10)

        self.lbl_progreso = ctk.CTkLabel(
            frame_ctrl, text="Progreso: 0 / 0", font=ctk.CTkFont(size=13, weight="bold")
        )
        self.lbl_progreso.pack(side="right", padx=15)

        self.barra_progreso = ctk.CTkProgressBar(self)
        self.barra_progreso.set(0)
        self.barra_progreso.pack(fill="x", padx=20, pady=(4, 6))

        # --- 4. Tabla de verificación y seguimiento ---
        ctk.CTkLabel(
            self,
            text="Vista previa de aprendices detectados (verifica documento y nombre antes de iniciar):",
            anchor="w",
            font=ctk.CTkFont(size=12, weight="bold"),
        ).pack(fill="x", padx=22, pady=(4, 2))

        frame_tabla = ctk.CTkFrame(self)
        frame_tabla.pack(fill="both", expand=True, padx=20, pady=(2, 6))

        style = ttk.Style()
        style.theme_use("clam")
        style.configure(
            "Sacer.Treeview",
            background="#ffffff",
            foreground="#1a1a1a",
            fieldbackground="#ffffff",
            rowheight=26,
            font=("Segoe UI", 10),
        )
        style.configure(
            "Sacer.Treeview.Heading",
            background="#1f538d",
            foreground="#ffffff",
            font=("Segoe UI", 10, "bold"),
            relief="flat",
        )
        style.map("Sacer.Treeview.Heading", background=[("active", "#14375e")])

        columnas = ("num", "documento", "nombre", "estado", "detalle")
        self.tree = ttk.Treeview(
            frame_tabla,
            columns=columnas,
            show="headings",
            style="Sacer.Treeview",
        )

        self.tree.heading("num", text="#")
        self.tree.heading("documento", text="Documento (Col C)")
        self.tree.heading("nombre", text="Nombre detectado")
        self.tree.heading("estado", text="Estado")
        self.tree.heading("detalle", text="Detalle SACER")

        self.tree.column("num", width=45, anchor="center", stretch=False)
        self.tree.column("documento", width=135, anchor="center", stretch=False)
        self.tree.column("nombre", width=250, anchor="w")
        self.tree.column("estado", width=115, anchor="center", stretch=False)
        self.tree.column("detalle", width=240, anchor="w")

        self.tree.tag_configure("pendiente", background="#ffffff")
        self.tree.tag_configure("procesando", background="#e8f1fb")
        self.tree.tag_configure("exitoso", background="#dff5e3")
        self.tree.tag_configure("alerta", background="#fff4d6")
        self.tree.tag_configure("error", background="#fde2e1")

        scroll_y = ttk.Scrollbar(frame_tabla, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll_y.set)

        self.tree.pack(side="left", fill="both", expand=True, padx=(6, 0), pady=6)
        scroll_y.pack(side="right", fill="y", padx=(0, 6), pady=6)

        # --- 5. Barra de estado inferior ---
        self.lbl_estado = ctk.CTkLabel(
            self,
            text="Estado: Esperando archivo Excel...",
            anchor="w",
            font=ctk.CTkFont(size=12),
            text_color=("gray30", "gray75"),
        )
        self.lbl_estado.pack(fill="x", padx=22, pady=(0, 10))

    # --- Helpers de UI ---
    def set_estado(self, mensaje: str):
        hora = datetime.now().strftime("%H:%M:%S")
        self.after(0, lambda: self.lbl_estado.configure(text=f"[{hora}] {mensaje}"))

    def actualizar_progreso(self, actual: int, total: int):
        fraccion = (actual / total) if total > 0 else 0

        def _update():
            self.barra_progreso.set(fraccion)
            self.lbl_progreso.configure(text=f"Progreso: {actual} / {total}")

        self.after(0, _update)

    def actualizar_fila_tabla(self, reg: dict, tag: str):
        def _update():
            self.tree.item(
                reg["item_id"],
                values=(reg["num"], reg["doc"], reg["nombre"], reg["estado"], reg["detalle"]),
                tags=(tag,),
            )
            self.tree.see(reg["item_id"])

        self.after(0, _update)

    def _finalizar_ui(self):
        self.en_ejecucion = False
        estado_inicio = "normal" if len(self.registros) > 0 else "disabled"
        self.btn_iniciar.configure(state=estado_inicio)
        self.btn_cargar.configure(state="normal")
        self.btn_detener.configure(state="disabled")

    @staticmethod
    def _limpiar_documento(valor) -> str:
        if valor is None:
            return ""
        txt = str(valor).strip()
        if txt.lower() in ("nan", "none"):
            return ""
        if txt.endswith(".0"):
            txt = txt[:-2]
        return txt

    @staticmethod
    def _limpiar_texto(valor) -> str:
        if valor is None:
            return ""
        txt = str(valor).strip()
        return "" if txt.lower() in ("nan", "none") else txt

    @staticmethod
    def _detectar_columnas_nombre(encabezados: list, filas_datos: list) -> list:
        col_nombre = None
        col_apellido = None

        for row in encabezados:
            for col_idx, val in enumerate(row):
                if col_idx == COL_DOC_IDX or val is None:
                    continue
                texto = str(val).strip().lower()
                if not texto:
                    continue
                if any(k in texto for k in ("nombre", "aprendiz", "estudiante")) and col_nombre is None:
                    col_nombre = col_idx
                elif "apellido" in texto and col_apellido is None:
                    col_apellido = col_idx

        if col_nombre is not None and col_apellido is not None and col_nombre != col_apellido:
            return [col_nombre, col_apellido]
        if col_nombre is not None:
            return [col_nombre]

        orden_cols = [1, 3, 0, 4] + list(range(5, MAX_COLS_LEER))
        muestra = filas_datos[:10]
        for col_idx in orden_cols:
            if col_idx == COL_DOC_IDX:
                continue
            for _, row in muestra:
                if col_idx < len(row) and row[col_idx] is not None:
                    val = str(row[col_idx]).strip()
                    if val and any(ch.isalpha() for ch in val):
                        return [col_idx]

        return []

    # --- Carga rápida en segundo plano ---
    def cargar_excel(self):
        if self.en_ejecucion:
            return

        ruta = filedialog.askopenfilename(
            title="Seleccionar archivo Excel de aprendices",
            filetypes=[("Archivos Excel", "*.xlsx *.xlsm")],
        )
        if not ruta:
            return

        self.btn_cargar.configure(state="disabled")
        self.btn_iniciar.configure(state="disabled")
        self.lbl_archivo.configure(text="Leyendo archivo Excel, por favor espera...")
        self.set_estado("Analizando archivo Excel...")

        hilo = threading.Thread(
            target=self._leer_excel_en_hilo, args=(ruta,), daemon=True
        )
        hilo.start()

    def _leer_excel_en_hilo(self, ruta: str):
        try:
            wb = openpyxl.load_workbook(ruta, read_only=True, data_only=True)
            ws = wb.active

            encabezados = []
            filas_datos = []
            vacios_seguidos = 0

            for num_fila, row in enumerate(
                ws.iter_rows(min_row=1, max_col=MAX_COLS_LEER, values_only=True),
                start=1,
            ):
                if num_fila < FILA_INICIO:
                    encabezados.append(row)
                    continue

                doc = (
                    self._limpiar_documento(row[COL_DOC_IDX])
                    if len(row) > COL_DOC_IDX
                    else ""
                )
                if not doc:
                    vacios_seguidos += 1
                    if vacios_seguidos >= 100:
                        break
                    continue

                vacios_seguidos = 0
                filas_datos.append((doc, row))

            wb.close()

            cols_nombre = self._detectar_columnas_nombre(encabezados, filas_datos)
            datos_limpios = []
            for consecutivo, (doc, row) in enumerate(filas_datos, start=1):
                partes_nombre = [
                    self._limpiar_texto(row[c]) for c in cols_nombre if c < len(row)
                ]
                nombre = " ".join(p for p in partes_nombre if p)
                datos_limpios.append((consecutivo, doc, nombre))

            self.after(0, lambda: self._poblar_tabla_excel(ruta, datos_limpios))

        except Exception as e:
            err_msg = str(e)
            self.after(0, lambda: self._error_carga_excel(err_msg))

    def _error_carga_excel(self, err_msg: str):
        self.btn_cargar.configure(state="normal")
        self.lbl_archivo.configure(text="Error al leer el archivo seleccionado.")
        self.set_estado("Error al cargar el Excel.")
        messagebox.showerror("Error al leer Excel", f"No se pudo abrir el archivo:\n{err_msg}")

    def _poblar_tabla_excel(self, ruta: str, datos_limpios: list):
        for item in self.tree.get_children():
            self.tree.delete(item)
        self.registros = []

        for consecutivo, doc, nombre in datos_limpios:
            item_id = self.tree.insert(
                "",
                "end",
                values=(consecutivo, doc, nombre, "Pendiente", ""),
                tags=("pendiente",),
            )
            self.registros.append(
                {
                    "item_id": item_id,
                    "num": consecutivo,
                    "doc": doc,
                    "nombre": nombre,
                    "estado": "Pendiente",
                    "detalle": "",
                }
            )

        self.ruta_excel = ruta
        total = len(self.registros)

        self.btn_cargar.configure(state="normal")
        self.lbl_contador.configure(text=f"Aprendices cargados para validar: {total}")
        self.lbl_archivo.configure(
            text=f"Archivo: {os.path.basename(ruta)}  |  Documentos leídos desde C4"
        )
        self.barra_progreso.set(0)
        self.lbl_progreso.configure(text=f"Progreso: 0 / {total}")

        if total > 0:
            self.btn_iniciar.configure(state="normal")
            self.set_estado(
                f"Excel cargado correctamente. {total} aprendices listos para validar."
            )
        else:
            self.btn_iniciar.configure(state="disabled")
            self.set_estado("No se encontraron documentos a partir de C4.")
            messagebox.showwarning(
                "Sin documentos en C4",
                "No se encontraron documentos a partir de la celda C4 en la primera hoja del Excel.",
            )

    # --- Control del proceso ---
    def iniciar_proceso(self):
        if self.en_ejecucion:
            return

        usuario = self.entry_usuario.get().strip()
        password = self.entry_password.get().strip()
        opcion_bienestar = self.entry_opcion.get().strip() or "1"

        if not usuario or not password:
            messagebox.showwarning("Faltan datos", "Ingresa tu usuario y contraseña de SACER.")
            return
        if not self.registros:
            messagebox.showwarning("Sin registros", "Carga primero un archivo Excel.")
            return

        headless = bool(self.chk_headless.get())

        self.stop_event.clear()
        self.en_ejecucion = True
        self.btn_iniciar.configure(state="disabled")
        self.btn_cargar.configure(state="disabled")
        self.btn_detener.configure(state="normal")
        self.barra_progreso.set(0)

        hilo = threading.Thread(
            target=self._ejecutar_robot,
            args=(usuario, password, opcion_bienestar, headless),
            daemon=True,
        )
        hilo.start()

    def detener_proceso(self):
        if self.en_ejecucion:
            self.stop_event.set()
            self.set_estado("Detención solicitada. Finalizando registro actual y guardando reporte...")
            self.btn_detener.configure(state="disabled")

    # --- Helpers de Playwright ---
    @staticmethod
    def _leer_texto_alerta(page) -> str:
        selectores = [
            ".swal2-html-container",
            ".swal2-title",
            ".swal-text",
            ".swal-title",
            ".modal.show .modal-body",
        ]
        partes = []
        for sel in selectores:
            loc = page.locator(sel).first
            try:
                if loc.is_visible(timeout=200):
                    texto = loc.inner_text().strip()
                    if texto and texto not in partes:
                        partes.append(texto)
            except Exception:
                pass
        return " | ".join(partes)

    def _cerrar_alerta_ok(self, page, timeout=5000):
        btn_ok = page.get_by_role("button", name="OK").first
        try:
            btn_ok.wait_for(state="visible", timeout=timeout)
            mensaje = self._leer_texto_alerta(page)
            btn_ok.click()
            try:
                btn_ok.wait_for(state="hidden", timeout=3000)
            except Exception:
                pass
            return True, mensaje
        except Exception:
            return False, ""

    def _ir_a_paz_y_salvos(self, page):
        input_doc = page.locator("#documento_aprendiz_verificacion_paz_y_salvos")
        page.goto(URL_PAZ_Y_SALVOS, wait_until="domcontentloaded")
        try:
            input_doc.wait_for(state="visible", timeout=5000)
            return True
        except Exception:
            pass

        try:
            page.get_by_role("link", name=re.compile("Certificación", re.IGNORECASE)).first.click()
            time.sleep(0.6)
            page.get_by_role("link").filter(has_text=re.compile(r"^$")).first.click()
            input_doc.wait_for(state="visible", timeout=7000)
            return True
        except Exception:
            return False

    @staticmethod
    def _seleccionar_si_bienestar(page, selector_bienestar, opcion_bienestar: str):
        """
        Selecciona la opción de Bienestar ('1' / 'Sí') y dispara eventos de cambio
        para asegurar que SACER reconozca la selección antes de hacer clic en Actualizar.
        """
        selector_bienestar.scroll_into_view_if_needed()
        seleccionado = False

        # Intento 1: seleccionar por value (ej. "1")
        try:
            selector_bienestar.select_option(value=opcion_bienestar, timeout=3000)
            if selector_bienestar.input_value() == opcion_bienestar:
                seleccionado = True
        except Exception:
            pass

        # Intento 2: seleccionar por texto visible ("Sí", "SI", "Si")
        if not seleccionado:
            try:
                selector_bienestar.select_option(
                    label=re.compile(r"^\s*s[ií]\s*$", re.IGNORECASE),
                    timeout=3000,
                )
                seleccionado = True
            except Exception:
                pass

        # Intento 3: seleccionar por JavaScript + disparar eventos nativos y jQuery
        if not seleccionado:
            seleccionado = page.evaluate(
                r"""(val) => {
                    const sel = document.querySelector('#selector_verificacion_pys_bienestar');
                    if (!sel) return false;
                    const opt = Array.from(sel.options).find(o => o.value === val)
                             || Array.from(sel.options).find(o => /^\s*s[ií]\s*$/i.test(o.textContent));
                    if (!opt) return false;
                    sel.value = opt.value;
                    sel.dispatchEvent(new Event('input', { bubbles: true }));
                    sel.dispatchEvent(new Event('change', { bubbles: true }));
                    if (window.jQuery) {
                        window.jQuery(sel).val(opt.value).trigger('change');
                    }
                    return true;
                }""",
                opcion_bienestar,
            )
        else:
            page.evaluate(
                r"""() => {
                    const sel = document.querySelector('#selector_verificacion_pys_bienestar');
                    if (sel) {
                        sel.dispatchEvent(new Event('input', { bubbles: true }));
                        sel.dispatchEvent(new Event('change', { bubbles: true }));
                        if (window.jQuery) {
                            window.jQuery(sel).trigger('change');
                        }
                    }
                }"""
            )

        if seleccionado:
            return True, ""

        # Diagnóstico: leer qué opciones tiene realmente el selector
        opciones = page.evaluate(
            r"""() => {
                const sel = document.querySelector('#selector_verificacion_pys_bienestar');
                if (!sel) return 'Selector no encontrado en el DOM';
                return Array.from(sel.options)
                    .map(o => `${o.value}="${o.textContent.trim()}"`)
                    .join(', ');
            }"""
        )
        return False, opciones

    # --- Flujo en Google Chrome ---
    def _ejecutar_robot(self, usuario, password, opcion_bienestar, headless):
        total = len(self.registros)

        try:
            with sync_playwright() as p:
                self.set_estado("Abriendo Google Chrome...")
                try:
                    browser = p.chromium.launch(channel="chrome", headless=headless)
                except Exception:
                    browser = p.chromium.launch(headless=headless)

                context = browser.new_context()
                page = context.new_page()

                # 1. Login
                self.set_estado("Iniciando sesión en SACER...")
                page.goto(URL_LOGIN, wait_until="domcontentloaded")
                page.get_by_role("spinbutton").fill(usuario)
                page.get_by_role("textbox").fill(password)
                page.get_by_role("button", name="Ingresar").click()

                self._cerrar_alerta_ok(page, timeout=8000)

                # 2. Módulo Paz y Salvos
                if not self._ir_a_paz_y_salvos(page):
                    self.set_estado("Error: No se pudo ingresar a Paz y Salvos. Revisa tus credenciales.")
                    self.after(
                        0,
                        lambda: messagebox.showerror(
                            "Error de acceso",
                            "No se pudo ingresar al módulo de Paz y Salvos.\nVerifica tu usuario y contraseña.",
                        ),
                    )
                    browser.close()
                    return

                input_doc = page.locator("#documento_aprendiz_verificacion_paz_y_salvos")
                btn_buscar = page.get_by_role("button", name="Buscar")
                selector_bienestar = page.locator("#selector_verificacion_pys_bienestar")
                btn_actualizar = page.get_by_role("button", name="Actualizar")
                btn_ok = page.get_by_role("button", name="OK").first

                # 3. Validación registro por registro
                for idx, reg in enumerate(self.registros, start=1):
                    if self.stop_event.is_set():
                        self.set_estado("Proceso detenido por el usuario.")
                        break

                    doc = reg["doc"]
                    nombre = reg["nombre"]

                    reg["estado"] = "Procesando..."
                    reg["detalle"] = ""
                    self.actualizar_fila_tabla(reg, "procesando")
                    self.set_estado(f"Validando [{idx}/{total}]: {doc} - {nombre}")

                    try:
                        # Limpiar y escribir el documento
                        input_doc.wait_for(state="visible", timeout=7000)
                        input_doc.click()
                        input_doc.fill("")
                        input_doc.fill(doc)

                        # Hacer clic en Buscar y esperar la respuesta real del servidor
                        try:
                            with page.expect_response(
                                lambda r: r.request.resource_type in ("xhr", "fetch", "document"),
                                timeout=6000,
                            ):
                                btn_buscar.click()
                        except Exception:
                            pass

                        # Breve espera para que SACER pinte los datos del aprendiz o la alerta
                        time.sleep(0.9)

                        estado_busqueda = "timeout"
                        mensaje_alerta = ""
                        inicio = time.time()
                        deshabilitado_desde = None

                        while time.time() - inicio < 10:
                            if btn_ok.is_visible():
                                _, mensaje_alerta = self._cerrar_alerta_ok(page, timeout=2000)
                                estado_busqueda = "alerta"
                                break

                            if selector_bienestar.is_visible():
                                if not selector_bienestar.is_disabled():
                                    estado_busqueda = "encontrado"
                                    break
                                else:
                                    if deshabilitado_desde is None:
                                        deshabilitado_desde = time.time()
                                    elif time.time() - deshabilitado_desde >= 2.0:
                                        estado_busqueda = "bloqueado"
                                        break
                            time.sleep(0.25)

                        if estado_busqueda == "alerta":
                            reg["estado"] = "No procesado"
                            reg["detalle"] = mensaje_alerta or "Alerta OK al buscar"
                            self.actualizar_fila_tabla(reg, "alerta")

                        elif estado_busqueda == "bloqueado":
                            reg["estado"] = "Bloqueado"
                            reg["detalle"] = "Selector Bienestar deshabilitado"
                            self.actualizar_fila_tabla(reg, "alerta")

                        elif estado_busqueda == "encontrado":
                            time.sleep(0.4)
                            ok_sel, info_opciones = self._seleccionar_si_bienestar(
                                page, selector_bienestar, opcion_bienestar
                            )

                            if not ok_sel:
                                reg["estado"] = "Error"
                                reg["detalle"] = f"No se pudo elegir Sí. Opciones: {info_opciones}"
                                self.actualizar_fila_tabla(reg, "error")
                            else:
                                time.sleep(0.4)
                                btn_actualizar.scroll_into_view_if_needed()
                                btn_actualizar.click()

                                ok_conf, msg_conf = self._cerrar_alerta_ok(page, timeout=8000)
                                reg["estado"] = "Exitoso"
                                reg["detalle"] = msg_conf or (
                                    "Actualizado correctamente" if ok_conf else "Actualizado"
                                )
                                self.actualizar_fila_tabla(reg, "exitoso")
                                time.sleep(0.5)

                        else:
                            reg["estado"] = "Error"
                            reg["detalle"] = "Tiempo de espera agotado"
                            self.actualizar_fila_tabla(reg, "error")

                    except Exception as err_fila:
                        reg["estado"] = "Error"
                        reg["detalle"] = str(err_fila)
                        self.actualizar_fila_tabla(reg, "error")
                        self._cerrar_alerta_ok(page, timeout=1000)

                    self.actualizar_progreso(idx, total)

                context.close()
                browser.close()

        except Exception as err_general:
            self.set_estado(f"Error crítico: {err_general}")
        finally:
            carpeta = os.path.dirname(self.ruta_excel)
            marca_tiempo = datetime.now().strftime("%Y%m%d_%H%M%S")
            ruta_reporte = os.path.join(carpeta, f"resultado_sacer_{marca_tiempo}.xlsx")

            try:
                df_salida = pd.DataFrame(
                    [
                        {
                            "Documento": r["doc"],
                            "Nombre": r["nombre"],
                            "Estado_Robot": r["estado"],
                            "Detalle_SACER": r["detalle"],
                        }
                        for r in self.registros
                    ]
                )
                df_salida.to_excel(ruta_reporte, index=False)
                self.set_estado(f"Finalizado. Reporte guardado en {os.path.basename(ruta_reporte)}")
                self.after(
                    0,
                    lambda: messagebox.showinfo(
                        "Proceso finalizado",
                        f"Validación completada.\n\nReporte guardado en:\n{ruta_reporte}",
                    ),
                )
            except Exception as err_save:
                self.set_estado(f"No se pudo guardar el reporte: {err_save}")

            self.after(0, self._finalizar_ui)


if __name__ == "__main__":
    app = RobotSacerApp()
    app.mainloop()