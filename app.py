"""
============================================================
GENERADOR DE CONTRATOS - MCBrokers
============================================================
Aplicacion de escritorio para generacion masiva de contratos.
100% Offline - Datos nunca salen de la computadora.
"""

import os
import sys
import threading
from datetime import datetime
from tkinter import (
    Tk, Frame, Label, Button, Checkbutton, BooleanVar,
    filedialog, messagebox, StringVar, Canvas,
    Listbox, Scrollbar, SINGLE, END, BOTH, LEFT, RIGHT,
    Y, X, TOP, BOTTOM, W, E, N, S, DISABLED, NORMAL
)
from tkinter import ttk
from tkinter import scrolledtext
from contract_engine import ContractEngine
from PIL import Image, ImageTk

# ============================================================
# PALETA DE COLORES - Material Design 3
# ============================================================
COLOR_BG = "#f8f9fa"
COLOR_PANEL = "#ffffff"
COLOR_PANEL_ALT = "#edeeef"
COLOR_BTN_PRIMARY = "#0c3474"
COLOR_BTN_SECONDARY = "#e7e8e9"
COLOR_TEXT = "#191c1d"
COLOR_TEXT_SECONDARY = "#434750"
COLOR_TEXT_MUTED = "#747781"
COLOR_ACCENT = "#ff5a5f"
COLOR_SUCCESS = "#4ade80"
COLOR_ERROR = "#ba1a1a"
COLOR_SECONDARY = "#ad3037"
COLOR_TERTIARY = "#273d00"
COLOR_LOG_BG = "#f3f4f5"
COLOR_LOG_TEXT = "#0c3474"
COLOR_BORDER = "#c4c6d2"
COLOR_PRIMARY_CONTAINER = "#2b4c8c"
COLOR_SECONDARY_CONTAINER = "#fe6b6e"
COLOR_SELECTED_BG = "#dde7f8"
COLOR_SELECTED_BORDER = "#0c3474"

# Fuente segun sistema operativo: "Segoe UI" no existe en macOS/Linux,
# ahi Tkinter caeria a una fuente generica sin avisar. Con esto se ve
# consistente y pulido en Windows, Mac y Linux.
if sys.platform == "win32":
    FONT_FAMILY = "Segoe UI"
elif sys.platform == "darwin":
    FONT_FAMILY = "Helvetica Neue"
else:
    FONT_FAMILY = "DejaVu Sans"

# Fuente monoespaciada (para logs/consolas): "Consolas" tampoco existe
# fuera de Windows.
if sys.platform == "win32":
    MONO_FONT_FAMILY = "Consolas"
elif sys.platform == "darwin":
    MONO_FONT_FAMILY = "Menlo"
else:
    MONO_FONT_FAMILY = "DejaVu Sans Mono"


class GeneradorContratosApp:
    def __init__(self, root):
        self.root = root
        self.engine = ContractEngine()
        self.ruta_excel = None
        self.columnas_excel = []
        self.checkboxes_contratos = {}
        
        # ==== CAMBIAR EL ÍCONO DE LA VENTANA ====
        try:
            # Intentar cargar .ico (Windows)
            import os
            icon_path = os.path.join(os.path.dirname(__file__), "logo_mcb.ico")
            
            # Si no existe el .ico, crearlo una sola vez desde el .png
            if not os.path.exists(icon_path):
                try:
                    img = Image.open(os.path.join(os.path.dirname(__file__), "logo_mcb.png"))
                    img.save(icon_path, format="ICO", sizes=[(32, 32), (64, 64), (128, 128)])
                    print("✅ logo_mcb.ico creado automáticamente")
                except Exception as e:
                    print(f"⚠️ No se pudo crear .ico: {e}")
            
            # Cargar el ícono
            self.root.iconbitmap(icon_path)
            
        except Exception as e:
            try:
                # Fallback: usar .png directamente (Linux/Mac)
                icon_img = Image.open(os.path.join(os.path.dirname(__file__), "logo_mcb.png"))
                icon_img.thumbnail((64, 64), Image.LANCZOS)
                icon_photo = ImageTk.PhotoImage(icon_img)
                self.root.iconphoto(True, icon_photo)
                self.icon_photo = icon_photo  # Guardar referencia
            except Exception as e2:
                print(f"⚠️ No se pudo cargar el ícono: {e2}")
        
        self.root.title("MCBrokers - Generador de Contratos")
        self.root.geometry("1200x800")
        self.root.minsize(1000, 700)
        self.root.configure(bg=COLOR_BG)

        self._crear_ui()
        self._actualizar_estado_contratos()

    def _crear_ui(self):
        """Crea toda la interfaz de usuario."""

        # ========== HEADER ==========
        header = Frame(self.root, bg=COLOR_BG, height=60)
        header.pack(fill="x", padx=20, pady=(15, 10))
        header.pack_propagate(False)

        # Logo area (left)
        logo_frame = Frame(header, bg=COLOR_BG)
        logo_frame.pack(side="left", fill="y")

        try:
            logo_img = Image.open("logo_mcb.png")
            # Usar thumbnail para mantener proporción (máximo 50px)
            logo_img.thumbnail((50, 50), Image.LANCZOS)
            logo_photo = ImageTk.PhotoImage(logo_img)
            
            lbl_logo_img = Label(logo_frame, image=logo_photo, bg=COLOR_BG)
            lbl_logo_img.image = logo_photo  # Mantener referencia
            lbl_logo_img.pack(side="left", padx=(0, 5))
        except:
            # MCBrokers text logo
            lbl_logo = Label(
                logo_frame,
                text="MCBrokers",
                font=(FONT_FAMILY, 16, "bold"),
                fg=COLOR_BTN_PRIMARY,
                bg=COLOR_BG
            )
            lbl_logo.pack(side="left", padx=(0, 15))
        # Title
        titulo = Label(
            header,
            text="GENERADOR DE CONTRATOS",
            font=(FONT_FAMILY, 18, "bold"),
            fg=COLOR_TEXT,
            bg=COLOR_BG
        )
        titulo.pack(side="left", pady=10)

        # Boton de ayuda (right)
        btn_ayuda = Button(
            header, text="AYUDA", width=12,
            command=self._mostrar_ayuda,
            bg=COLOR_BTN_SECONDARY, fg=COLOR_TEXT, relief="flat",
            font=(FONT_FAMILY, 10, "bold"),
            cursor="hand2"
        )
        btn_ayuda.pack(side="right", pady=10)

        # ========== CONTENIDO PRINCIPAL (3 columnas) ==========
        main_frame = Frame(self.root, bg=COLOR_BG)
        main_frame.pack(fill="both", expand=True, padx=20, pady=10)
        main_frame.grid_columnconfigure((0, 1, 2), weight=1, uniform="group1")
        main_frame.grid_rowconfigure(0, weight=1)

        # --- COLUMNA 1: Excel ---
        self._crear_panel_excel(main_frame, 0)

        # --- COLUMNA 2: Contratos ---
        self._crear_panel_contratos(main_frame, 1)

        # --- COLUMNA 3: Generacion ---
        self._crear_panel_generacion(main_frame, 2)

        # ========== LOG / CONSOLA ==========
        self._crear_panel_log()

        # ========== FOOTER ==========
        footer = Frame(self.root, bg=COLOR_BG, height=30)
        footer.pack(fill="x", padx=20, pady=(5, 10))
        footer.pack_propagate(False)

        self.lbl_status = Label(
            footer, text="[SISTEMA] Listo para procesar. Por favor cargue un archivo Excel.",
            font=(MONO_FONT_FAMILY, 9), fg=COLOR_TEXT_SECONDARY, bg=COLOR_BG
        )
        self.lbl_status.pack(side="left", pady=5)

        version = Label(
            footer, text="v2.4.0 - MCBrokers Local & Seguro",
            font=(MONO_FONT_FAMILY, 9), fg=COLOR_TEXT_MUTED, bg=COLOR_BG
        )
        version.pack(side="right", pady=5)

    def _crear_panel_excel(self, parent, col):
        """Panel para cargar y visualizar el Excel."""
        frame = Frame(parent, bg=COLOR_PANEL, bd=1, relief="solid", highlightbackground=COLOR_BORDER, highlightthickness=1)
        frame.grid(row=0, column=col, padx=10, pady=5, sticky="nsew")

        # Header del panel
        header_frame = Frame(frame, bg=COLOR_PANEL, height=40)
        header_frame.pack(fill="x", padx=15, pady=(15, 0))
        header_frame.pack_propagate(False)

        titulo = Label(
            header_frame, text="ARCHIVO EXCEL",
            font=(FONT_FAMILY, 13, "bold"),
            fg=COLOR_BTN_PRIMARY, bg=COLOR_PANEL
        )
        titulo.pack(pady=8)

        # Boton cargar
        btn_frame = Frame(frame, bg=COLOR_PANEL)
        btn_frame.pack(fill="x", padx=15, pady=10)

        self.btn_cargar = Button(
            btn_frame, text="CARGAR EXCEL",
            command=self._cargar_excel,
            bg=COLOR_BTN_PRIMARY, fg="white", relief="flat",
            font=(FONT_FAMILY, 12, "bold"),
            width=20, height=1,
            cursor="hand2"
        )
        self.btn_cargar.pack(pady=5)

        # Info del archivo
        self.lbl_excel_info = Label(
            frame, text="Ningun archivo cargado",
            font=(FONT_FAMILY, 10), fg=COLOR_TEXT_MUTED, bg=COLOR_PANEL,
            justify="center"
        )
        self.lbl_excel_info.pack(pady=5)

        # Separador
        sep = Frame(frame, bg=COLOR_BORDER, height=1)
        sep.pack(fill="x", padx=15, pady=10)

        # Columnas detectadas
        cols_header = Label(
            frame, text="COLUMNAS DETECTADAS",
            font=(FONT_FAMILY, 11, "bold"),
            fg=COLOR_TEXT, bg=COLOR_PANEL,
            anchor="w"
        )
        cols_header.pack(fill="x", padx=15, pady=(0, 5))

        # Listbox with scrollbar for columns
        list_frame = Frame(frame, bg=COLOR_PANEL)
        list_frame.pack(fill="both", expand=True, padx=15, pady=(0, 15))

        scrollbar = Scrollbar(list_frame, bg=COLOR_PANEL)
        scrollbar.pack(side="right", fill="y")

        self.list_columnas = Listbox(
            list_frame, bg=COLOR_PANEL, fg=COLOR_BTN_PRIMARY,
            font=(MONO_FONT_FAMILY, 10), selectmode=SINGLE,
            yscrollcommand=scrollbar.set, relief="flat",
            highlightthickness=0, bd=0,
            selectbackground=COLOR_BTN_PRIMARY,
            selectforeground="white"
        )
        self.list_columnas.pack(side="left", fill="both", expand=True)
        scrollbar.config(command=self.list_columnas.yview)

    def _crear_panel_contratos(self, parent, col):
        """Panel para seleccionar contratos a generar."""
        frame = Frame(parent, bg=COLOR_PANEL, bd=1, relief="solid", highlightbackground=COLOR_BORDER, highlightthickness=1)
        frame.grid(row=0, column=col, padx=10, pady=5, sticky="nsew")

        # Header del panel
        header_frame = Frame(frame, bg=COLOR_PANEL, height=40)
        header_frame.pack(fill="x", padx=15, pady=(15, 0))
        header_frame.pack_propagate(False)

        titulo = Label(
            header_frame, text="CONTRATOS DISPONIBLES",
            font=(FONT_FAMILY, 13, "bold"),
            fg=COLOR_BTN_PRIMARY, bg=COLOR_PANEL
        )
        titulo.pack(pady=8)

        # Botones de seleccion rapida
        btn_frame = Frame(frame, bg=COLOR_PANEL)
        btn_frame.pack(fill="x", padx=15, pady=10)

        buttons = [
            ("TODOS", self._seleccionar_todos),
            ("NINGUNO", self._deseleccionar_todos),
            ("ONBOARDING", self._seleccionar_onboarding),
            ("BAJA", self._seleccionar_baja),
        ]

        for text, cmd in buttons:
            Button(
                btn_frame, text=text, width=10,
                command=cmd,
                bg=COLOR_BTN_SECONDARY, fg=COLOR_TEXT, relief="flat",
                font=(FONT_FAMILY, 9, "bold"),
                cursor="hand2"
            ).pack(side="left", padx=2)

        # Separador
        sep = Frame(frame, bg=COLOR_BORDER, height=1)
        sep.pack(fill="x", padx=15, pady=5)

        # Scrollable frame for contracts
        scroll_container = Frame(frame, bg=COLOR_PANEL)
        scroll_container.pack(padx=15, pady=5, fill="both", expand=True)

        canvas = Canvas(scroll_container, bg=COLOR_PANEL, highlightthickness=0)
        scrollbar = Scrollbar(scroll_container, orient="vertical", command=canvas.yview, bg=COLOR_PANEL)
        self.frame_contratos = Frame(canvas, bg=COLOR_PANEL)

        self.frame_contratos.bind(
            "<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
        )

        canvas.create_window((0, 0), window=self.frame_contratos, anchor="nw")
        canvas.configure(yscrollcommand=scrollbar.set)

        canvas.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        # Bind mousewheel to scroll
        def _on_mousewheel(event):
            canvas.yview_scroll(int(-1*(event.delta/120)), "units")
        canvas.bind_all("<MouseWheel>", _on_mousewheel)

        self._renderizar_contratos()

    def _renderizar_contratos(self):
        """Renderiza la lista de contratos disponibles."""
        # Limpiar
        for widget in self.frame_contratos.winfo_children():
            widget.destroy()

        contratos = self.engine.obtener_contratos_disponibles()

        if not contratos:
            Label(
                self.frame_contratos,
                text="No hay contratos configurados",
                fg=COLOR_TEXT_MUTED, bg=COLOR_PANEL,
                font=(FONT_FAMILY, 10)
            ).pack(pady=20)
            return

        for c in contratos:
            existe = c["existe"]

            # Card para cada contrato (toda la tarjeta es clickeable)
            card = Frame(
                self.frame_contratos, bg=COLOR_PANEL, bd=0,
                highlightbackground=COLOR_BORDER, highlightthickness=1,
                cursor=("hand2" if existe else "arrow")
            )
            card.pack(fill="x", pady=4, padx=2)

            # Checkbox + info
            item = Frame(card, bg=COLOR_PANEL)
            item.pack(fill="x", padx=10, pady=10)

            # Checkbox grande y visible (glifo unicode grande, no el
            # Checkbutton nativo diminuto de Tk)
            check_lbl = Label(
                item, text="\u2610", font=(FONT_FAMILY, 22, "bold"),
                fg=(COLOR_TEXT_MUTED if existe else COLOR_BORDER),
                bg=COLOR_PANEL, width=2
            )
            check_lbl.pack(side="left", padx=(0, 10))

            # Info
            info_frame = Frame(item, bg=COLOR_PANEL)
            info_frame.pack(side="left", fill="x", expand=True)

            estado = "OK" if existe else "X"
            color_estado = COLOR_SUCCESS if existe else COLOR_TEXT_MUTED

            # Nombre del contrato
            nombre_frame = Frame(info_frame, bg=COLOR_PANEL)
            nombre_frame.pack(fill="x")

            lbl_estado = Label(
                nombre_frame,
                text=f"[{estado}]",
                font=(FONT_FAMILY, 10, "bold"),
                fg=color_estado, bg=COLOR_PANEL
            )
            lbl_estado.pack(side="left")

            nombre = Label(
                nombre_frame,
                text=f" {c['nombre']}",
                font=(FONT_FAMILY, 11, "bold" if existe else "normal"),
                fg=COLOR_TEXT, bg=COLOR_PANEL,
                anchor="w", justify="left"
            )
            nombre.pack(side="left")

            # Descripcion
            desc = Label(
                info_frame,
                text=c["descripcion"],
                font=(FONT_FAMILY, 9),
                fg=COLOR_TEXT_SECONDARY, bg=COLOR_PANEL,
                anchor="w", wraplength=280, justify="left"
            )
            desc.pack(fill="x", pady=(2, 0))

            # Variables
            vars_lbl = None
            if c["variables"]:
                vars_text = f"Vars: {', '.join(c['variables'][:3])}"
                if len(c["variables"]) > 3:
                    vars_text += f" +{len(c['variables'])-3} mas"
                vars_lbl = Label(
                    info_frame,
                    text=vars_text,
                    font=(MONO_FONT_FAMILY, 8),
                    fg=COLOR_SECONDARY, bg=COLOR_PANEL,
                    anchor="w"
                )
                vars_lbl.pack(fill="x", pady=(2, 0))

            # Widgets cuyo fondo debe cambiar segun el estado seleccionado
            fondo_widgets = [card, item, info_frame, nombre_frame, lbl_estado, nombre, desc]
            if vars_lbl is not None:
                fondo_widgets.append(vars_lbl)

            var = BooleanVar(value=False)

            def _actualizar_visual(*_args, var=var, check_lbl=check_lbl,
                                    fondo_widgets=fondo_widgets, card=card, existe=existe):
                if not existe:
                    return
                seleccionado = var.get()
                if seleccionado:
                    bg = COLOR_SELECTED_BG
                    check_lbl.configure(text="\u2611", fg=COLOR_SELECTED_BORDER, bg=bg)
                    card.configure(highlightbackground=COLOR_SELECTED_BORDER, highlightthickness=2)
                else:
                    bg = COLOR_PANEL
                    check_lbl.configure(text="\u2610", fg=COLOR_TEXT_MUTED, bg=bg)
                    card.configure(highlightbackground=COLOR_BORDER, highlightthickness=1)
                for w in fondo_widgets:
                    w.configure(bg=bg)
                # Mantiene el resumen y el boton de generar sincronizados
                # cada vez que cambia CUALQUIER checkbox (manual o por los
                # botones de seleccion rapida), permitiendo elegir varios
                # contratos libremente.
                self._actualizar_resumen()

            var.trace_add("write", _actualizar_visual)

            if existe:
                def _toggle(_event=None, var=var):
                    var.set(not var.get())

                check_lbl.bind("<Button-1>", _toggle)
                for w in fondo_widgets:
                    w.bind("<Button-1>", _toggle)
            else:
                check_lbl.configure(text="\u2715")
                for w in fondo_widgets:
                    w.configure(bg=COLOR_PANEL_ALT)

            self.checkboxes_contratos[c["clave"]] = {
                "var": var,
                "check_lbl": check_lbl,
                "existe": existe
            }

    def _crear_panel_generacion(self, parent, col):
        """Panel para generar los contratos."""
        frame = Frame(parent, bg=COLOR_PANEL, bd=1, relief="solid", highlightbackground=COLOR_BORDER, highlightthickness=1)
        frame.grid(row=0, column=col, padx=10, pady=5, sticky="nsew")

        # Header del panel
        header_frame = Frame(frame, bg=COLOR_PANEL, height=40)
        header_frame.pack(fill="x", padx=15, pady=(15, 0))
        header_frame.pack_propagate(False)

        titulo = Label(
            header_frame, text="GENERACION",
            font=(FONT_FAMILY, 13, "bold"),
            fg=COLOR_BTN_PRIMARY, bg=COLOR_PANEL
        )
        titulo.pack(pady=8)

        # Configuracion
        config_frame = Frame(frame, bg=COLOR_PANEL)
        config_frame.pack(fill="x", padx=15, pady=10)

        Label(
            config_frame, text="COLUMNA ID (NOMBRE CARPETA):",
            font=(FONT_FAMILY, 10, "bold"), fg=COLOR_TEXT, bg=COLOR_PANEL,
            anchor="w"
        ).pack(fill="x")

        self.combo_id = ttk.Combobox(
            config_frame, values=["NOMBRE", "ID", "EMAIL"],
            width=25, state="readonly",
            font=(FONT_FAMILY, 10)
        )
        self.combo_id.set("NOMBRE")
        self.combo_id.pack(pady=5, fill="x")

        # Separador
        sep = Frame(frame, bg=COLOR_BORDER, height=1)
        sep.pack(fill="x", padx=15, pady=10)

        # Resumen de proceso
        resumen_header = Label(
            frame, text="RESUMEN DE PROCESO",
            font=(FONT_FAMILY, 11, "bold"),
            fg=COLOR_TEXT, bg=COLOR_PANEL,
            anchor="w"
        )
        resumen_header.pack(fill="x", padx=15, pady=(0, 5))

        self.frame_resumen = Frame(frame, bg=COLOR_PANEL_ALT, bd=1, relief="solid", highlightbackground=COLOR_BORDER, highlightthickness=1)
        self.frame_resumen.pack(fill="x", padx=15, pady=5)

        self.lbl_resumen = Label(
            self.frame_resumen,
            text="Registros en Excel: 0\nDocumentos Seleccionados: 0\nPaquetes a Generar: 0",
            font=(FONT_FAMILY, 10),
            fg=COLOR_TEXT, bg=COLOR_PANEL_ALT,
            justify="left", anchor="w"
        )
        self.lbl_resumen.pack(padx=15, pady=15, fill="x")

        # Separador
        sep2 = Frame(frame, bg=COLOR_BORDER, height=1)
        sep2.pack(fill="x", padx=15, pady=10)

        # Boton generar
        self.btn_generar = Button(
            frame, text="GENERAR CONTRATOS",
            command=self._iniciar_generacion,
            bg=COLOR_SECONDARY_CONTAINER, fg="white", relief="flat",
            font=(FONT_FAMILY, 14, "bold"),
            width=22, height=2,
            state=DISABLED,
            cursor="hand2"
        )
        self.btn_generar.pack(pady=15)

        # Boton abrir carpeta
        self.btn_abrir = Button(
            frame, text="ABRIR CARPETA DE SALIDA",
            command=self._abrir_carpeta,
            bg=COLOR_BTN_SECONDARY, fg=COLOR_TEXT, relief="flat",
            font=(FONT_FAMILY, 10, "bold"),
            width=25, height=1,
            cursor="hand2"
        )
        self.btn_abrir.pack(pady=5)

        # Barra de progreso
        self.progress = ttk.Progressbar(frame, length=250, mode="indeterminate")
        self.progress.pack(pady=10)
        self.progress.pack_forget()

    def _crear_panel_log(self):
        """Panel de log/consola."""
        log_frame = Frame(self.root, bg=COLOR_LOG_BG, bd=0, height=150)
        log_frame.pack(fill="x", padx=20, pady=(10, 5))
        log_frame.pack_propagate(False)

        # Header del log
        log_header = Frame(log_frame, bg=COLOR_LOG_BG, height=30)
        log_header.pack(fill="x", padx=10, pady=(5, 0))
        log_header.pack_propagate(False)

        Label(
            log_header, text="LOG DEL SISTEMA V2.4.0",
            font=(FONT_FAMILY, 10, "bold"),
            fg="white", bg=COLOR_LOG_BG,
            anchor="w"
        ).pack(side="left", pady=5)

        self.txt_log = scrolledtext.ScrolledText(
            log_frame, height=5,
            font=(MONO_FONT_FAMILY, 9),
            bg=COLOR_LOG_BG, fg=COLOR_LOG_TEXT,
            relief="flat", state=DISABLED,
            wrap="word",
            insertbackground=COLOR_TEXT
        )
        self.txt_log.pack(fill="both", expand=True, padx=10, pady=5)

    # ========== ACCIONES ==========

    def _log(self, mensaje, tipo="info"):
        """Agrega mensaje al log."""
        self.txt_log.configure(state=NORMAL)
        timestamp = datetime.now().strftime("%H:%M:%S")

        colores = {
            "info": COLOR_LOG_TEXT,
            "success": COLOR_SUCCESS,
            "error": COLOR_ACCENT,
            "warning": "#fbbf24"
        }
        color = colores.get(tipo, colores["info"])

        self.txt_log.insert(END, f"[{timestamp}] {mensaje}\n")
        self.txt_log.configure(state=DISABLED)
        self.txt_log.see(END)
        self.root.update_idletasks()

    def _cargar_excel(self):
        """Abre dialogo para seleccionar Excel."""
        ruta = filedialog.askopenfilename(
            title="Seleccionar archivo Excel",
            filetypes=[("Excel", "*.xlsx *.xls"), ("Todos", "*.*")]
        )

        if not ruta:
            return

        self.ruta_excel = ruta
        nombre = os.path.basename(ruta)

        try:
            headers, registros = self.engine.leer_excel(ruta)
            self.columnas_excel = headers

            # Actualizar UI
            self.lbl_excel_info.configure(
                text=f"Archivo: {nombre}\nRegistros: {len(registros)}\nColumnas: {len(headers)}",
                fg=COLOR_TEXT
            )

            # Actualizar combo ID
            columnas_validas = [h for h in headers if h]
            self.combo_id.configure(values=columnas_validas)
            if columnas_validas:
                self.combo_id.set(columnas_validas[0])

            # Mostrar columnas en listbox
            self.list_columnas.delete(0, END)
            for col in headers:
                if col:
                    self.list_columnas.insert(END, f"- {col}")

            self._actualizar_resumen()
            self._log(f"Excel cargado: {nombre} ({len(registros)} registros, {len(headers)} columnas)", "success")

        except Exception as e:
            messagebox.showerror("Error", f"No se pudo leer el Excel:\n{str(e)}")
            self._log(f"Error cargando Excel: {str(e)}", "error")

    def _actualizar_estado_contratos(self):
        pass

    def _seleccionar_todos(self):
        for clave, data in self.checkboxes_contratos.items():
            if data["existe"]:
                data["var"].set(True)
        self._actualizar_resumen()

    def _deseleccionar_todos(self):
        for data in self.checkboxes_contratos.values():
            data["var"].set(False)
        self._actualizar_resumen()

    def _seleccionar_onboarding(self):
        onboarding = ["privacidad", "confidencialidad", "contrato_3meses", "contrato_indeterminado"]
        for clave, data in self.checkboxes_contratos.items():
            data["var"].set(clave in onboarding and data["existe"])
        self._actualizar_resumen()

    def _seleccionar_baja(self):
        baja = ["finiquito", "termino_laboral"]
        for clave, data in self.checkboxes_contratos.items():
            data["var"].set(clave in baja and data["existe"])
        self._actualizar_resumen()

    def _obtener_seleccionados(self):
        return [
            clave for clave, data in self.checkboxes_contratos.items()
            if data["var"].get() and data["existe"]
        ]

    def _actualizar_resumen(self):
        seleccionados = self._obtener_seleccionados()

        if self.ruta_excel:
            try:
                _, registros = self.engine.leer_excel(self.ruta_excel)
                total_registros = len(registros)
            except:
                total_registros = 0
        else:
            total_registros = 0

        total_contratos = len(seleccionados)
        total_paquetes = total_registros * total_contratos

        self.lbl_resumen.configure(
            text=f"Registros en Excel: {total_registros}\n"
                 f"Documentos Seleccionados: {total_contratos}\n"
                 f"Paquetes a Generar: {total_paquetes}"
        )

        if self.ruta_excel and total_contratos > 0:
            self.btn_generar.configure(state=NORMAL, bg=COLOR_SECONDARY_CONTAINER)
        else:
            self.btn_generar.configure(state=DISABLED, bg=COLOR_TEXT_MUTED)

    def _iniciar_generacion(self):
        seleccionados = self._obtener_seleccionados()

        if not self.ruta_excel:
            messagebox.showwarning("Atencion", "Carga un archivo Excel primero.")
            return

        if not seleccionados:
            messagebox.showwarning("Atencion", "Selecciona al menos un contrato.")
            return

        _, registros = self.engine.leer_excel(self.ruta_excel)
        total = len(registros) * len(seleccionados)

        if not messagebox.askyesno(
            "Confirmar generacion",
            f"Se generaran {total} archivos de contrato\n"
            f"para {len(registros)} registros.\n\n"
            f"Continuar?"
        ):
            return

        hilo = threading.Thread(
            target=self._generar_en_hilo,
            args=(seleccionados,)
        )
        hilo.daemon = True
        hilo.start()

    def _generar_en_hilo(self, seleccionados):
        self.root.after(0, lambda: self._preparar_generacion())

        try:
            columna_id = self.combo_id.get()

            self.root.after(0, lambda: self._log(
                f"Iniciando generacion con columna ID: {columna_id}...", "info"
            ))

            resultados = self.engine.generar_todos(
                self.ruta_excel,
                seleccionados,
                columna_id
            )

            self.root.after(0, lambda: self._finalizar_generacion(resultados))

        except Exception as e:
            import traceback
            error_msg = f"Error fatal: {str(e)}\n{traceback.format_exc()}"
            self.root.after(0, lambda: self._log(error_msg, "error"))
            self.root.after(0, lambda: self.progress.pack_forget())
            self.root.after(0, lambda: self.btn_generar.configure(
                state=NORMAL, text="GENERAR CONTRATOS", bg=COLOR_SECONDARY_CONTAINER
            ))

    def _preparar_generacion(self):
        self.btn_generar.configure(state=DISABLED, text="Generando...")
        self.progress.pack(pady=10)
        self.progress.start()

    def _finalizar_generacion(self, resultados):
        self.progress.stop()
        self.progress.pack_forget()
        self.btn_generar.configure(state=NORMAL, text="GENERAR CONTRATOS")

        generados = resultados["generados"]
        errores = len(resultados["errores"])
        total_archivos = sum(c['total_archivos'] for c in resultados['carpetas'])
        total_exitosos = sum(c['exitosos'] for c in resultados['carpetas'])
        total_fallidos = sum(c['fallidos'] for c in resultados['carpetas'])

        # Log resumen
        self._log("=" * 50, "info")
        self._log(f"GENERACION COMPLETADA", "success")
        self._log(f"  Registros procesados: {generados}/{resultados['total_registros']}", "info")
        self._log(f"  Archivos generados: {total_exitosos}/{total_archivos}", "info")
        if total_fallidos > 0:
            self._log(f"  Archivos con error: {total_fallidos}", "error")
        if errores > 0:
            self._log(f"  Registros con error: {errores}", "error")
        self._log("=" * 50, "info")

        # Log detalle por carpeta
        for carpeta in resultados["carpetas"]:
            self._log(
                f"  [{carpeta['carpeta']}] {carpeta['exitosos']}/{carpeta['total_archivos']} archivos",
                "success" if carpeta['fallidos'] == 0 else "warning"
            )

        # Log detalle por archivo
        for detalle in resultados.get("detalle", []):
            if detalle['estado'] == "OK":
                self._log(
                    f"    OK: {detalle['contrato']} ({detalle['reemplazos']} reemplazos)",
                    "success"
                )
            else:
                self._log(
                    f"    ERROR: {detalle['contrato']} - {detalle['error']}",
                    "error"
                )

        # Errores de registro
        for err in resultados["errores"]:
            self._log(f"  ERROR en registro {err['registro']} ({err['nombre']}): {err['error']}", "error")

        # Mensaje final
        if total_fallidos == 0 and errores == 0:
            messagebox.showinfo(
                "Completado!",
                f"Se generaron {total_exitosos} archivos de contrato\n"
                f"para {generados} registros.\n\n"
                f"Ubicacion: {os.path.abspath(self.engine.output_dir)}"
            )
            self._abrir_carpeta()
        else:
            messagebox.showwarning(
                "Completado con errores",
                f"Archivos exitosos: {total_exitosos}\n"
                f"Archivos fallidos: {total_fallidos}\n"
                f"Errores de registro: {errores}\n\n"
                f"Revisa el log para mas detalles."
            )

    def _abrir_carpeta(self):
        ruta = os.path.abspath(self.engine.output_dir)
        os.makedirs(ruta, exist_ok=True)

        if sys.platform == "win32":
            os.startfile(ruta)
        elif sys.platform == "darwin":
            os.system(f'open "{ruta}"')
        else:
            os.system(f'xdg-open "{ruta}"')

    def _mostrar_ayuda(self):
        ayuda_texto = """
GUIA DE USO - MCBrokers Generador de Contratos

1. PREPARA TUS PLANTILLAS
   - Crea archivos .docx en la carpeta /plantillas/
   - Usa variables en formato {{VARIABLE_EN_MAYUSCULAS}}
   - Ejemplo: {{NOMBRE_CONTRATANTE}}, {{FECHA_INICIO}}, {{SALARIO}}

2. PREPARA TU EXCEL
   - La primera fila debe tener los nombres de columnas
   - Usa MAYUSCULAS y SIN ESPACIOS (ej: NOMBRE_CONTRATANTE)
   - Cada fila = 1 persona/contratante
   - Soporta 1 a 100+ registros

3. EJECUTA LA APLICACION
   - Carga el Excel
   - Selecciona los contratos a generar
   - Elige la columna ID (para nombrar carpetas)
   - Genera!

4. RESULTADO
   - Se crea una carpeta por cada registro
   - Dentro, los contratos seleccionados ya rellenados
   - Todo se guarda en /output/

SEGURIDAD
   - 100% offline - Sin conexion a internet
   - Los datos nunca salen de tu computadora
   - Ideal para informacion confidencial

ESTRUCTURA
   proyecto-contratos/
   |-- plantillas/     <- Tus .docx con {{VARIABLES}}
   |-- output/         <- Contratos generados (auto)
   |-- app.py          <- Esta aplicacion
   |-- contract_engine.py <- Motor

AGREGAR NUEVOS CONTRATOS
   Abre contract_engine.py y busca:
   # AQUI ECHA MAS CONTRATOS
   Sigue el formato del diccionario para agregar mas.
        """

        top = Tk()
        top.title("Ayuda - MCBrokers Generador de Contratos")
        top.geometry("700x600")
        top.configure(bg=COLOR_BG)

        textbox = scrolledtext.ScrolledText(
            top, font=(MONO_FONT_FAMILY, 11),
            bg=COLOR_LOG_BG, fg=COLOR_LOG_TEXT,
            relief="flat", wrap="word"
        )
        textbox.pack(fill="both", expand=True, padx=20, pady=20)
        textbox.insert("1.0", ayuda_texto)
        textbox.configure(state=DISABLED)

        top.mainloop()


if __name__ == "__main__":
    root = Tk()
    app = GeneradorContratosApp(root)
    root.mainloop()
