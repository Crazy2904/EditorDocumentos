import os
import re
import json
import subprocess
import tkinter as tk
from tkinter import filedialog, StringVar, messagebox, simpledialog, END
from tkinter import ttk
from docxtpl import DocxTemplate
from jinja2 import Template, exceptions as jinja_exceptions
from docx import Document
from tkinter.scrolledtext import ScrolledText
import tkinter.font as tkfont
import webbrowser

# ----------------------------
# Config
# ----------------------------
CONFIG_FILE = "config.json"

def cargar_config():
    try:
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except FileNotFoundError:
        return {
            "plantillas": [],
            "campos": [],
            "cbo_listas": {},
            "output_name": "Documento_generado.docx",
            "valores": {}
        }

def guardar_config():
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        config["output_name"] = output_var.get()
        config["output_dir"] = output_dir_var.get()
        config["doc_a_editar"] = doc_a_editar_var.get()
        config["sobrescribir"] = bool(sobrescribir_var.get())

        # Guardar valores de los campos del formulario
        config["valores"] = {nombre: var.get() for nombre, var in campos_vars.items()}

        json.dump(config, f, indent=4, ensure_ascii=False)  

config = cargar_config()

# ----------------------------
# Helpers y validaciones
# ----------------------------
def make_safe_key(campo):
    return re.sub(r'\W+', '_', campo)

def limpiar_nombre_archivo(nombre):
    return re.sub(r'[<>:"/\\|?*]', '_', nombre)

def validar_placeholders(ruta_plantilla):
    try:
        doc = Document(ruta_plantilla)
    except Exception as e:
        messagebox.showerror("Error", f"No se pudo abrir la plantilla:\n{e}")
        return False
    texto = "\n".join(p.text for p in doc.paragraphs)
    placeholders = re.findall(r"{{(.*?)}}", texto)
    invalidos = [ph.strip() for ph in placeholders if not re.match(r"^[A-Za-z0-9_]+$", ph.strip())]
    if invalidos:
        msg = "⚠️ Se encontraron placeholders inválidos:\n\n" + "\n".join(f"- {ph}" for ph in invalidos)
        msg += "\n\nOpciones:\n1. Renombrar en el Word (ej. 'Modelo_laptop').\n2. Usar notación: {{ data[\"Nombre con espacios\"] }}."
        messagebox.showwarning("Validación de placeholders", msg)
        return False
    return True

def validar_valor(valor, tipo):
    """Return (True, normalized_or_same) or (False, error_message)"""
    if not valor or tipo is None or tipo == "libre":
        return True, valor
    if tipo == "numeros":
        if re.fullmatch(r"\d+", valor):
            return True, valor
        return False, "Solo números"
    if tipo == "letras":
        if re.fullmatch(r"[A-Za-zÁÉÍÓÚáéíóúÑñ\s]+", valor):
            return True, valor
        return False, "Solo letras"
    if tipo == "dinero":
        s = valor.replace(" ", "")
        # intentamos quitar comas de miles y convertir
        try:
            num = float(s.replace(",", ""))
            # formato con coma de miles y punto decimal: 1,339.08
            return True, f"{num:,.2f}"
        except Exception:
            return False, "Formato dinero inválido"
    return True, valor

# ----------------------------
# Generar documento
# ----------------------------
def generar():
    plantilla = plantilla_var.get()
    if not plantilla:
        messagebox.showwarning("Atención", "Debes seleccionar una plantilla.")
        return

    # ======================================================
    # 🔹 NUEVO BLOQUE: editar documento o abrir Word Web
    # ======================================================
    ruta_salida = campos_vars.get("archivo_salida", tk.StringVar()).get().strip()

    if ruta_salida:
        # --- Si es enlace web (Word Online, SharePoint, etc.) ---
        if ruta_salida.lower().startswith("http"):
            import webbrowser
            webbrowser.open(ruta_salida)
            messagebox.showinfo(
                "Enlace abierto",
                "Se ha abierto el documento en Word Web para edición compartida."
            )
            return

        # --- Si es archivo local ---
        elif os.path.exists(ruta_salida) and ruta_salida.lower().endswith(".docx"):
            try:
                from docx import Document
                doc = Document(ruta_salida)

                # 🔧 Puedes modificar aquí qué se actualiza
                doc.add_paragraph("Documento actualizado automáticamente desde el generador.")

                doc.save(ruta_salida)
                messagebox.showinfo(
                    "Éxito",
                    f"El documento '{os.path.basename(ruta_salida)}' fue actualizado correctamente."
                )

                # Intentar abrir el documento actualizado
                try:
                    if os.name == 'nt':
                        os.startfile(ruta_salida)
                    else:
                        subprocess.call(["open" if sys.platform == "darwin" else "xdg-open", ruta_salida])
                except Exception:
                    pass

                return

            except Exception as e:
                messagebox.showerror("Error al editar documento", str(e))
                return

    # ======================================================
    # 🔹 FLUJO NORMAL: generar nuevo documento desde plantilla
    # ======================================================
    datos_original = {}

    for campo_cfg in config.get("campos", []):
        nombre = campo_cfg["nombre"]
        widget = campos_widgets.get(nombre)

        # Obtener valor según tipo
        if widget is None:
            valor = ""
        elif isinstance(widget, tk.Text):
            valor = widget.get("1.0", "end-1c")
        elif isinstance(widget, (ttk.Combobox, ttk.Entry)):
            valor = widget.get()
        elif isinstance(widget, (tk.StringVar, tk.IntVar, tk.BooleanVar)):
            valor = str(widget.get())
        else:
            try:
                valor = widget.get()
            except Exception:
                valor = ""

        # Validaciones
        if campo_cfg.get("obligatorio") and not valor.strip():
            messagebox.showwarning("Atención", f"El campo obligatorio '{nombre}' está vacío.")
            return

        validacion = campo_cfg.get("validacion", "libre")
        if valor.strip():
            ok, resultado = validar_valor(valor, validacion)
            if not ok:
                messagebox.showwarning("Atención", f"El valor del campo '{nombre}' no es válido ({resultado}).")
                return
            valor = resultado

        datos_original[nombre] = valor

    # Guardar config
    config["valores"] = datos_original
    config["output_name"] = output_var.get()
    config["output_dir"] = output_dir_var.get()
    config["doc_a_editar"] = doc_a_editar_var.get()
    guardar_config()

    # Preparar contexto para DocxTemplate
    context = {make_safe_key(c["nombre"]): v for c, v in zip(config["campos"], datos_original.values())}
    context['data'] = datos_original

    try:
        doc = DocxTemplate(plantilla)
        doc.render(context)

        raw_output = output_var.get().strip() or "Documento_generado.docx"
        rendered_name = Template(raw_output).render({'data': datos_original, **context})
        outname = limpiar_nombre_archivo(rendered_name)
        output_dir = output_dir_var.get().strip() or os.getcwd()
        salida = os.path.join(output_dir, outname)

        # Manejar sobrescribir
        if sobrescribir_var.get() and doc_a_editar_var.get().strip():
            salida = doc_a_editar_var.get().strip()
        elif os.path.exists(salida):
            resp = messagebox.askyesno(
                "Archivo existente",
                f"El archivo '{outname}' ya existe.\n\n¿Deseas sobrescribirlo?\n(Si no, se creará una copia)."
            )
            if not resp:
                base, ext = os.path.splitext(salida)
                counter = 1
                while os.path.exists(f"{base} ({counter}){ext}"):
                    counter += 1
                salida = f"{base} ({counter}){ext}"

        doc.save(salida)

        try:
            if os.name == 'nt':
                os.startfile(salida)
            else:
                subprocess.call(["open" if sys.platform == "darwin" else "xdg-open", salida])
        except Exception as e:
            messagebox.showwarning("Atención", f"Documento generado pero no se pudo abrir automáticamente:\n{e}")

        messagebox.showinfo("Éxito", f"Documento generado:\n{salida}")

    except jinja_exceptions.TemplateSyntaxError as e:
        messagebox.showerror("Error de plantilla", f"Error al renderizar la plantilla:\n{e}")
    except Exception as e:
        messagebox.showerror("Error", f"Error al generar el documento:\n{e}")

# ----------------------------
# UI principal: Notebook + pestañas
# ----------------------------
root = tk.Tk()
root.title("Generador de Documentos Dinámico")
root.geometry("1000x700")

# Abrir maximizado
if os.name == 'nt':
    root.state("zoomed")  # Windows
else:
    root.attributes("-zoomed", True)

style = ttk.Style()
style.theme_use("clam")

notebook = ttk.Notebook(root)
notebook.pack(fill="both", expand=True)

# pestañas
tab_form = ttk.Frame(notebook)
tab_form.columnconfigure(0, weight=3)  # Canvas con campos
tab_form.columnconfigure(1, weight=2)  # Preview
tab_form.rowconfigure(0, weight=1)
tab_campos = ttk.Frame(notebook)
tab_listas = ttk.Frame(notebook)
notebook.add(tab_form, text="Formulario")
notebook.add(tab_campos, text="Gestor de Campos")
notebook.add(tab_listas, text="Gestor de Listas")
# guardar índice de pestaña listas para saltos
tab_listas_index = notebook.index(tab_listas)

# ----------------------------
# PESTAÑA: Formulario (con scroll solo para campos)
# ----------------------------

# Frame superior: plantilla (siempre visible)
frame_plantilla = ttk.Frame(tab_form, padding=8)
frame_plantilla.pack(fill="x")

plantilla_var = StringVar(value=config.get("plantillas")[0] if config.get("plantillas") else "")
combo_plantillas = ttk.Combobox(frame_plantilla, textvariable=plantilla_var, width=120)
combo_plantillas.pack(side="left", padx=10, pady=6)

def seleccionar_plantilla():
    ruta = filedialog.askopenfilename(title="Seleccionar plantilla", filetypes=[("Word", "*.docx")])
    if ruta:
        if validar_placeholders(ruta):
            plantilla_var.set(ruta)
            if ruta not in config.get("plantillas", []):
                config.setdefault("plantillas", []).append(ruta)
                guardar_config()
                actualizar_plantillas()

ttk.Button(frame_plantilla, text="...", width=3, command=seleccionar_plantilla).pack(side="left", padx=6)


def actualizar_plantillas():
    combo_plantillas['values'] = config.get("plantillas", [])
actualizar_plantillas()


# ----------------------------
# Canvas scrollable para los campos
# ----------------------------

# Frame principal dividido en campos y vista previa
paned = ttk.Panedwindow(tab_form, orient="horizontal")
paned.pack(fill="both", expand=True)

# ----------------------------
# Panel izquierdo: campos con scroll
# ----------------------------
frame_campos_scroll = ttk.Frame(paned)
paned.add(frame_campos_scroll, weight=3)  # solo añadir al paned

canvas = tk.Canvas(frame_campos_scroll)
scrollbar = ttk.Scrollbar(frame_campos_scroll, orient="vertical", command=canvas.yview)
scrollable_frame = ttk.Frame(canvas)

scrollable_frame.bind(
    "<Configure>",
    lambda e: canvas.configure(scrollregion=canvas.bbox("all"))
)

canvas.create_window((0,0), window=scrollable_frame, anchor="nw")
canvas.configure(yscrollcommand=scrollbar.set)

canvas.pack(side="left", fill="both", expand=True)
scrollbar.pack(side="right", fill="y")

frame_form = scrollable_frame

# Panel derecho: vista previa plantilla
preview_frame = ttk.Frame(paned)
paned.add(preview_frame, weight=2)  # agregar al PanedWindow

preview_text = ScrolledText(preview_frame, width=20, height=35, wrap="word")
preview_text.pack(fill="both", expand=True)
preview_text.configure(state="disabled")

def actualizar_vista_previa(ruta=None):
    ruta = ruta or plantilla_var.get()
    if not ruta or not os.path.exists(ruta):
        preview_text.configure(state="normal")
        preview_text.delete("1.0", END)
        preview_text.insert("1.0", "No hay plantilla seleccionada.")
        preview_text.configure(state="disabled")
        return

    try:
        doc = Document(ruta)
        contenido = ""
        for p in doc.paragraphs:
            # intentar separar títulos y negritas con mayúsculas (simula Word)
            text = p.text.strip()
            if not text:
                contenido += "\n"
            else:
                contenido += text + "\n"
        preview_text.configure(state="normal")
        preview_text.delete("1.0", END)
        preview_text.insert("1.0", contenido)
        preview_text.configure(state="disabled")
    except Exception as e:
        preview_text.configure(state="normal")
        preview_text.delete("1.0", END)
        preview_text.insert("1.0", f"Error al abrir la plantilla:\n{e}")
        preview_text.configure(state="disabled")

# cargar vista previa inicial
actualizar_vista_previa()

# Actualizar vista previa cuando cambia la plantilla
plantilla_var.trace_add("write", lambda *args: actualizar_vista_previa())

if "campos_vars" not in globals():
    campos_vars = {}

def construir_salida():
    # --- Campo para seleccionar archivo o enlace ---
    lbl = ttk.Label(frame_salida, text="Seleccionar archivo a editar o enlace Word Web:", style="Custom.TLabel")
    lbl.pack(anchor="w", padx=10, pady=(8, 2))

    archivo_var = StringVar(value=config.get("archivo_salida", ""))
    campos_vars["archivo_salida"] = archivo_var

    frm_archivo = ttk.Frame(frame_salida)
    frm_archivo.pack(fill="x", padx=10, pady=5)

    ent_archivo = ttk.Entry(frm_archivo, textvariable=archivo_var, width=80, style="Custom.TEntry")
    ent_archivo.pack(side="left", fill="x", expand=True, padx=(0, 6))

    def seleccionar_archivo():
        ruta = filedialog.askopenfilename(
            title="Seleccionar documento Word",
            filetypes=[("Documentos Word", "*.docx"), ("Todos los archivos", "*.*")]
        )
        if ruta:
            archivo_var.set(ruta)
            config["archivo_salida"] = ruta
            guardar_config()
        else:
            # Si cancela, permitir pegar un enlace
            enlace = simpledialog.askstring("Enlace Word Web", "Pega el enlace al documento Word (OneDrive o Word Web):")
            if enlace:
                archivo_var.set(enlace)
                config["archivo_salida"] = enlace
                guardar_config()

    btn_examinar = ttk.Button(frm_archivo, text="Examinar...", style="Custom.TButton", command=seleccionar_archivo)
    btn_examinar.pack(side="left")

    # 🔹 Botón para abrir el archivo o enlace
    def abrir_archivo():
        ruta = archivo_var.get().strip()
        if not ruta:
            messagebox.showwarning("Atención", "No se ha especificado ningún archivo o enlace.")
            return

        # Si es enlace web → abrir en navegador
        if ruta.lower().startswith("http"):
            webbrowser.open(ruta)
        else:
            if not os.path.exists(ruta):
                messagebox.showerror("Error", f"El archivo no existe:\n{ruta}")
                return
            os.startfile(ruta)

    ttk.Button(frame_salida, text="Abrir documento", style="Custom.TButton", command=abrir_archivo).pack(anchor="w", padx=10, pady=(5, 12))

# ----------------------------
# PESTAÑA: Salida
# ----------------------------
tab_salida = ttk.Frame(notebook)
notebook.add(tab_salida, text="Salida")
tab_salida_index = notebook.index(tab_salida)

frame_salida = ttk.Frame(tab_salida, padding=8)
frame_salida.pack(fill="both", expand=True)
construir_salida()


sobrescribir_var = tk.BooleanVar()
sobrescribir_var.set(config.get("sobrescribir", False))

def toggle_sobrescribir():
    if sobrescribir_var.get():
        # Modo sobrescribir → bloquear salida, habilitar edición
        entry_output.config(state="disabled")
        entry_output_dir.config(state="disabled")
        btn_output_dir.config(state="disabled")

        entry_doc_editar.config(state="normal")
        btn_doc_editar.config(state="normal")
    else:
        # Modo crear copia → habilitar salida, bloquear edición
        entry_output.config(state="normal")
        entry_output_dir.config(state="normal")
        btn_output_dir.config(state="normal")

        entry_doc_editar.config(state="disabled")
        btn_doc_editar.config(state="disabled")

ttk.Checkbutton(
    frame_salida,
    text="Sobrescribir documento seleccionado al generar",
    variable=sobrescribir_var,
    command=toggle_sobrescribir
).pack(anchor="nw", padx=10, pady=4)


output_var = StringVar(value=config.get("output_name", "Documento_generado.docx"))
output_dir_var = StringVar(value=config.get("output_dir", os.getcwd()))
doc_a_editar_var = StringVar(value=config.get("doc_a_editar", ""))  # ruta del doc seleccionado para editar

# Función para seleccionar documento Word a editar
def seleccionar_doc_a_editar():
    ruta = filedialog.askopenfilename(
        title="Seleccionar documento Word",
        filetypes=[("Word", "*.docx")]
    )
    if ruta:
        doc_a_editar_var.set(ruta)

# Función auxiliar para elegir carpeta
def seleccionar_carpeta(var):
    carpeta = filedialog.askdirectory()
    if carpeta:
        var.set(carpeta)

# Abrir documento seleccionado (Actualizar)
def actualizar_documento():
    ruta = doc_a_editar_var.get().strip()
    if not ruta or not os.path.exists(ruta):
        messagebox.showwarning("Atención", "Debes seleccionar un documento válido.")
        return
    try:
        if os.name == 'nt':
            os.startfile(ruta)
        else:
            subprocess.call(["open" if sys.platform == "darwin" else "xdg-open", ruta])
    except Exception as e:
        messagebox.showerror("Error", f"No se pudo abrir el documento:\n{e}")




# Nombre del archivo de salida
ttk.Label(frame_salida, text="Nombre de archivo de salida:").pack(anchor="nw", padx=10, pady=2)
entry_output = ttk.Entry(frame_salida, textvariable=output_var, width=100)
entry_output.pack(anchor="nw", padx=10, pady=2)

# Documento a editar
ttk.Label(frame_salida, text="Documento a editar:").pack(anchor="nw", padx=10, pady=2)
entry_doc_editar = ttk.Entry(frame_salida, textvariable=doc_a_editar_var, width=100)
entry_doc_editar.pack(anchor="nw", padx=10, pady=2)

btn_doc_editar = ttk.Button(frame_salida, text="Seleccionar documento...", command=seleccionar_doc_a_editar)
btn_doc_editar.pack(anchor="nw", padx=10, pady=2)

# Botón para abrir documento seleccionado
ttk.Button(frame_salida, text="Actualizar documento", command=actualizar_documento).pack(anchor="nw", padx=10, pady=6)


# Carpeta de salida
ttk.Label(frame_salida, text="Carpeta de salida:").pack(anchor="nw", padx=10, pady=2)
entry_output_dir = ttk.Entry(frame_salida, textvariable=output_dir_var, width=100)
entry_output_dir.pack(anchor="nw", padx=10, pady=2)

btn_output_dir = ttk.Button(
    frame_salida,
    text="Seleccionar carpeta...",
    command=lambda: seleccionar_carpeta(output_dir_var)
)
btn_output_dir.pack(anchor="nw", padx=10, pady=2)


toggle_sobrescribir()

# variables y widgets del formulario (globales dentro del módulo)
campos_vars = {}
campos_widgets = {}
selected_list_for_focus = None  # nombre de lista que queremos preseleccionar al abrir pestaña Listas

def aplicar_tema(modo="oscuro"):
    style = ttk.Style()

    if modo == "oscuro":
        bg = "#2B2B2B"
        fg = "#E6E6E6"
        entry_bg = "#3C3F41"
        accent = "#4E94CE"
    else:  # claro
        bg = "#E9E1E1"
        fg = "#000000"
        entry_bg = "#F0F0F0"
        accent = "#0078D7"

    # Configuración general
    style.configure("TLabel", background=bg, foreground=fg, font=("Consolas", 10))
    style.configure("TFrame", background=bg)
    style.configure("TButton", font=("Consolas", 10), padding=4)

    # Botón personalizado
    style.configure("Custom.TButton", background=accent, foreground="#FFFFFF")
    style.map("Custom.TButton",
              background=[("active", "#6BA4E7")],
              foreground=[("disabled", "#999999")])

    # Entry/Combobox
    style.configure("Custom.TCombobox",
                    fieldbackground=entry_bg,
                    background=entry_bg,
                    foreground=fg,
                    selectbackground=accent,
                    selectforeground="#FFFFFF",
                    arrowcolor=fg,
                    padding=3,
                    font=("Consolas", 10))

    # Scrollbar
    style.configure("Custom.Vertical.TScrollbar",
                    troughcolor=bg,
                    background=entry_bg,
                    arrowcolor=fg)
    

def construir_formulario():
    # limpiar
    for w in frame_form.winfo_children():
        w.destroy()

    # --- aplicar tema (puedes poner "claro" u "oscuro") ---
    aplicar_tema("claro")

    # --- función para ajustar altura ---
    def ajustar_altura(text_widget, scrollbar):
        contenido = text_widget.get("1.0", "end-1c")
        if not contenido.strip():
            text_widget.configure(height=1)
            scrollbar.grid_remove()
            return

        fuente = tkfont.Font(font=text_widget.cget("font"))
        ancho_caracter = fuente.measure("0") or 8
        ancho_pixeles = text_widget.winfo_width()
        if ancho_pixeles <= 1:
            ancho_pixeles = 560  # ≈ 70 chars

        chars_por_linea = max(1, ancho_pixeles // ancho_caracter)

        # contar líneas visuales
        lineas = 0
        for linea in contenido.split("\n"):
            lineas += (len(linea) // chars_por_linea) + 1

        if lineas <= 3:
            text_widget.configure(height=lineas)
            scrollbar.grid_remove()
        else:
            text_widget.configure(height=3)
            scrollbar.grid()

    # --- construir los campos ---
    for idx, campo in enumerate(config.get("campos", []), start=1):
        nombre = campo["nombre"]
        obligatorio = campo.get("obligatorio", False)
        texto_lbl = nombre + (" *" if obligatorio else "")

        lbl = ttk.Label(frame_form, text=texto_lbl, style="TLabel")
        lbl.grid(row=idx, column=0, sticky="w", padx=5, pady=4)

        inicial = config.get("valores", {}).get(nombre, "")
        var = StringVar(value=inicial)
        campos_vars[nombre] = var

        widget = None

        if campo.get("tipo") == "combo":
            lista_nombre = campo.get("lista", "")
            opciones = config.get("cbo_listas", {}).get(lista_nombre, [])
            widget = ttk.Combobox(
                frame_form,
                textvariable=var,
                values=opciones,
                width=70,
                style="Custom.TCombobox"
            )
            widget.grid(row=idx, column=1, sticky="ew", padx=5, pady=4)

        else:
            frame_texto = ttk.Frame(frame_form)
            frame_texto.grid(row=idx, column=1, sticky="ew", padx=5, pady=4)

            scrollbar = ttk.Scrollbar(frame_texto, orient="vertical", style="Custom.Vertical.TScrollbar")
            widget = tk.Text(
                frame_texto,
                height=1,
                width=70,
                wrap="word",
                yscrollcommand=scrollbar.set,
                font=("Consolas", 10),
                bg="#999999",  # fondo oscuro
                fg="#030202",  # texto claro
                insertbackground="#E6E6E6",  # cursor visible
                relief="flat",
                padx=4,
                pady=4
            )
            scrollbar.config(command=widget.yview)

            widget.grid(row=0, column=0, sticky="ew")
            scrollbar.grid(row=0, column=1, sticky="ns")
            frame_texto.columnconfigure(0, weight=1)

            if inicial:
                widget.insert("1.0", inicial)

            def actualizar_var(event=None, var=var, widget=widget, scrollbar=scrollbar):
                var.set(widget.get("1.0", "end-1c"))
                ajustar_altura(widget, scrollbar)

            widget.bind("<KeyRelease>", actualizar_var)
            widget.bind("<Configure>", lambda e, w=widget, s=scrollbar: ajustar_altura(w, s))

            ajustar_altura(widget, scrollbar)

        campos_widgets[nombre] = widget

        # Botón de edición
        ttk.Button(
            frame_form,
            text="✎",
            width=3,
            style="Custom.TButton",
            command=lambda i=idx-1: editar_campo_dialog(index=i, nuevo=False)
        ).grid(row=idx, column=2, sticky="w", padx=4)

    # botones finales
    last_row = len(config.get("campos", [])) + 2
    ttk.Button(frame_form, text="Generar Documento", style="Custom.TButton", command=generar).grid(row=last_row, column=1, sticky="e", padx=6, pady=8)
    ttk.Button(frame_salida, text="Actualizar documento", style="Custom.TButton", command=actualizar_documento).pack(anchor="nw", padx=10, pady=6)
    ttk.Button(frame_form, text="Limpiar (no persistentes)", style="Custom.TButton", command=lambda: limpiar_campos()).grid(row=last_row, column=2, sticky="w", padx=6, pady=8)

    frame_form.columnconfigure(1, weight=1)

            # --- permitir scroll global con rueda del mouse ---
    def _on_mousewheel(event):
        widget = event.widget
        # ⚡ si el widget actual es un Combobox, dejamos que use su propio scroll
        if isinstance(widget, ttk.Combobox):
            return

        delta = -1 * (event.delta // 120) if event.delta else (1 if event.num == 5 else -1)
        canvas.yview_scroll(delta, "units")

    # Vincular el evento de la rueda del mouse a toda la ventana
    frame_form.bind_all("<MouseWheel>", _on_mousewheel)   # Windows y Mac
    frame_form.bind_all("<Button-4>", _on_mousewheel)     # Linux scroll up
    frame_form.bind_all("<Button-5>", _on_mousewheel)     # Linux scroll down



def limpiar_campos():
    for campo in config.get("campos", []):
        # Si el campo es persistente, lo dejamos igual
        if campo.get("persistente"):
            continue

        nombre = campo["nombre"]
        var = campos_vars.get(nombre)
        widget = campos_widgets.get(nombre)

        # Limpiar StringVar o Combobox
        if isinstance(var, StringVar):
            var.set("")

        # Limpiar widget Text
        if isinstance(widget, tk.Text):
            widget.delete("1.0", "end")

        # Limpiar Combobox (visual)
        elif isinstance(widget, ttk.Combobox):
            widget.set("")

def on_closing():
    # guarda lo último antes de cerrar
    guardar_config()
    root.destroy()

root.protocol("WM_DELETE_WINDOW", on_closing)


# ----------------------------
# PESTAÑA: Gestor de Listas
# ----------------------------
def construir_gestor_listas():
    # limpiar
    for w in frame_listas.winfo_children():
        w.destroy()

    # --- Combobox de listas existentes ---
    lbl_listas = ttk.Label(frame_listas, text="Lista:", style="Custom.TLabel")
    lbl_listas.grid(row=0, column=0, sticky="w", padx=5, pady=6)

    cbo_listas_var = StringVar()
    cbo_listas = ttk.Combobox(
        frame_listas,
        textvariable=cbo_listas_var,
        values=list(config.get("cbo_listas", {}).keys()),
        state="readonly",
        width=40,
        style="Custom.TCombobox"
    )
    cbo_listas.grid(row=0, column=1, sticky="ew", padx=5, pady=6)

    # --- Listbox para mostrar valores ---
    lbl_valores = ttk.Label(frame_listas, text="Valores:", style="Custom.TLabel")
    lbl_valores.grid(row=1, column=0, sticky="nw", padx=5, pady=6)

    lst_valores = tk.Listbox(
        frame_listas,
        height=12,
        width=50,
        selectmode="browse"
    )
    lst_valores.grid(row=1, column=1, sticky="ew", padx=5, pady=6)

    # Scrollbar para la lista
    scrollbar = ttk.Scrollbar(frame_listas, orient="vertical", command=lst_valores.yview)
    lst_valores.config(yscrollcommand=scrollbar.set)
    scrollbar.grid(row=1, column=2, sticky="ns")

    # --- Campo para agregar valores ---
    lbl_new_val = ttk.Label(frame_listas, text="Valor a agregar:", style="Custom.TLabel")
    lbl_new_val.grid(row=2, column=0, sticky="e", padx=5, pady=6)

    new_val_var = StringVar()
    ent_new = ttk.Entry(frame_listas, textvariable=new_val_var, width=40, style="Custom.TEntry")
    ent_new.grid(row=2, column=1, sticky="ew", padx=5, pady=6)

    # --- Funciones internas ---
    def actualizar_lista(*args):
        lst_valores.delete(0, tk.END)
        lista_sel = cbo_listas_var.get()
        if lista_sel and lista_sel in config.get("cbo_listas", {}):
            for v in config["cbo_listas"][lista_sel]:
                lst_valores.insert(tk.END, v)

    def add_val(*args):
        lista_sel = cbo_listas_var.get()
        if not lista_sel:
            messagebox.showwarning("Atención", "Selecciona una lista primero.")
            return
        v = new_val_var.get().strip()
        if not v:
            return
        lst = config.setdefault("cbo_listas", {}).setdefault(lista_sel, [])
        if v not in lst:
            lst.append(v)
            guardar_config()
            actualizar_lista()
            new_val_var.set("")

    def del_val():
        lista_sel = cbo_listas_var.get()
        sel = lst_valores.curselection()
        if not sel or not lista_sel:
            return
        idx = sel[0]
        lst = config.get("cbo_listas", {}).get(lista_sel, [])
        if idx < len(lst):
            lst.pop(idx)
            guardar_config()
            actualizar_lista()

    def add_list():
        name = simpledialog.askstring("Nueva lista", "Nombre de la lista:")
        if not name:
            return
        if name in config.get("cbo_listas", {}):
            messagebox.showerror("Error", "Ya existe una lista con ese nombre.")
            return
        config.setdefault("cbo_listas", {})[name] = []
        guardar_config()
        cbo_listas["values"] = list(config["cbo_listas"].keys())
        cbo_listas_var.set(name)

    def del_list():
        lista_sel = cbo_listas_var.get()
        if not lista_sel:
            return
        if messagebox.askyesno("Confirmar", f"¿Eliminar lista '{lista_sel}'?"):
            config.get("cbo_listas", {}).pop(lista_sel, None)
            guardar_config()
            cbo_listas["values"] = list(config["cbo_listas"].keys())
            cbo_listas_var.set("")
            lst_valores.delete(0, tk.END)

    # --- Botones ---
    fbtn = ttk.Frame(frame_listas)
    fbtn.grid(row=1, column=3, sticky="n", padx=6)
    ttk.Button(fbtn, text="Crear lista", style="Custom.TButton", command=add_list).pack(fill="x", pady=3)
    ttk.Button(fbtn, text="Eliminar lista", style="Custom.TButton", command=del_list).pack(fill="x", pady=3)
    ttk.Separator(fbtn, orient="horizontal").pack(fill="x", pady=6)
    ttk.Button(fbtn, text="Agregar valor", style="Custom.TButton", command=add_val).pack(fill="x", pady=3)
    ttk.Button(fbtn, text="Eliminar valor", style="Custom.TButton", command=del_val).pack(fill="x", pady=3)

    # 🔹 Vincular tecla Enter en el campo de entrada
    ent_new.bind("<Return>", add_val)

    # --- Cargar lista seleccionada ---
    cbo_listas_var.trace_add("write", actualizar_lista)

    frame_listas.columnconfigure(1, weight=1)

# helper: cuando pulsas ✎ al lado de un combo en el formulario
def focus_lista_from_form(lista_nombre):
    global selected_list_for_focus
    # si no hay lista asignada, preguntar para crear/seleccionar
    if not lista_nombre:
        crear = messagebox.askyesno("Asignar lista", "Este campo no tiene una lista asignada. ¿Deseas crear una lista ahora?")
        if crear:
            nombre = simpledialog.askstring("Nueva lista", "Nombre de la nueva lista:")
            if not nombre:
                return
            config.setdefault("cbo_listas", {})[nombre] = []
            guardar_config()
            lista_nombre = nombre
        else:
            return

    selected_list_for_focus = lista_nombre
    notebook.select(tab_listas_index)
    construir_gestor_listas()
    # reconstruir formulario por si se hizo algún cambio
    construir_formulario()
    selected_list_for_focus = None

# ----------------------------
# PESTAÑA: Gestor de Campos
# ----------------------------
def construir_gestor_campos():
    for w in frame_campos.winfo_children():
        w.destroy()

    lbl = ttk.Label(frame_campos, text="Campos definidos:")
    lbl.grid(row=0, column=0, sticky="w", padx=5, pady=6)

    # --- Tabla con Treeview ---
    cols = ("#","Nombre","Tipo","Validación","Oblig.","Persist.","Lista")
    tree = ttk.Treeview(frame_campos, columns=cols, show="headings", height=15)
    tree.grid(row=1, column=0, sticky="nsew", padx=5, pady=5)

    # Configurar encabezados
    for col in cols:
        tree.heading(col, text=col)
        if col == "#":
            tree.column(col, anchor="center", width=30)   
        elif col == "Nombre":
            tree.column(col, anchor="w", width=200)
        else:
            tree.column(col, anchor="w", width=120)
    # Insertar filas
    for i, campo in enumerate(config.get("campos", []), start=1):
        nombre = campo.get("nombre", "")
        tipo = campo.get("tipo", "texto")
        validacion = campo.get("validacion", "libre")
        obligatorio = " ✔" if campo.get("obligatorio") else ""
        persistente = "✔" if campo.get("persistente") else ""
        lista = campo.get("lista","") if campo.get("tipo")=="combo" else ""
        tree.insert("", "end", iid=i-1, values=(i, nombre, tipo, validacion, obligatorio, persistente, lista))

    # --- Scrollbar vertical ---
    vsb = ttk.Scrollbar(frame_campos, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=vsb.set)
    vsb.grid(row=1, column=1, sticky="ns")

    # --- Botones a la derecha ---
    fbtn = ttk.Frame(frame_campos)
    fbtn.grid(row=1, column=2, sticky="n", padx=6)

    def agregar():
        editar_campo_dialog(nuevo=True)

    def editar():
        sel = tree.selection()
        if not sel:
            messagebox.showwarning("Atención", "Selecciona un campo para editar.")
            return
        idx = int(sel[0])
        editar_campo_dialog(index=idx, nuevo=False)

    def eliminar():
        sel = tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        if messagebox.askyesno("Confirmar", "¿Eliminar el campo seleccionado?"):
            config["campos"].pop(idx)
            guardar_config()
            construir_gestor_campos()
            construir_formulario()

    def subir():
        sel = tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        if idx == 0:
            return
        config["campos"][idx-1], config["campos"][idx] = config["campos"][idx], config["campos"][idx-1]
        guardar_config()
        construir_gestor_campos()
        construir_formulario()
        tree.selection_set(idx-1)
        tree.focus(idx-1)

    def bajar():
        sel = tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        if idx == len(config.get("campos", [])) - 1:
            return
        config["campos"][idx+1], config["campos"][idx] = config["campos"][idx], config["campos"][idx+1]
        guardar_config()
        construir_gestor_campos()
        construir_formulario()
        tree.selection_set(idx+1)
        tree.focus(idx+1)

    ttk.Button(fbtn, text="Agregar", command=agregar).pack(fill="x", pady=3)
    ttk.Button(fbtn, text="Editar", command=editar).pack(fill="x", pady=3)
    ttk.Button(fbtn, text="Eliminar", command=eliminar).pack(fill="x", pady=3)
    ttk.Separator(fbtn, orient="horizontal").pack(fill="x", pady=6)
    ttk.Button(fbtn, text="Subir", command=subir).pack(fill="x", pady=3)
    ttk.Button(fbtn, text="Bajar", command=bajar).pack(fill="x", pady=3)

    frame_campos.rowconfigure(1, weight=1)
    frame_campos.columnconfigure(0, weight=1)

def editar_campo_dialog(index=None, nuevo=False):
    if not nuevo and index is None:
        return
    if nuevo:
        campo = {"nombre":"", "tipo":"text", "validacion":"libre", "lista":"", "obligatorio":False, "persistente":False}
    else:
        campo = dict(config["campos"][index])

    win = tk.Toplevel(root)
    win.title("Editar campo" if not nuevo else "Nuevo campo")
    win.grab_set()

    ttk.Label(win, text="Nombre:").grid(row=0, column=0, sticky="e", padx=5, pady=4)
    ent_nombre = ttk.Entry(win, width=50)
    ent_nombre.insert(0, campo.get("nombre",""))
    ent_nombre.grid(row=0, column=1, padx=5, pady=4)

    ttk.Label(win, text="Tipo:").grid(row=1, column=0, sticky="e", padx=5, pady=4)
    cmb_tipo = ttk.Combobox(win, values=["text","combo"], width=47)
    cmb_tipo.set(campo.get("tipo","text"))
    cmb_tipo.grid(row=1, column=1, padx=5, pady=4)

    ttk.Label(win, text="Validación:").grid(row=2, column=0, sticky="e", padx=5, pady=4)
    cmb_val = ttk.Combobox(win, values=["libre","letras","numeros","dinero"], width=47)
    cmb_val.set(campo.get("validacion","libre"))
    cmb_val.grid(row=2, column=1, padx=5, pady=4)

    ttk.Label(win, text="Lista (si es combo):").grid(row=3, column=0, sticky="e", padx=5, pady=4)
    cmb_lista = ttk.Combobox(win, values=list(config.get("cbo_listas", {}).keys()), width=47)
    cmb_lista.set(campo.get("lista",""))
    cmb_lista.grid(row=3, column=1, padx=5, pady=4)

    var_obl = tk.BooleanVar(value=campo.get("obligatorio", False))
    chk_obl = ttk.Checkbutton(win, text="Obligatorio", variable=var_obl)
    chk_obl.grid(row=4, column=1, sticky="w", padx=5, pady=2)

    var_pers = tk.BooleanVar(value=campo.get("persistente", False))
    chk_pers = ttk.Checkbutton(win, text="Persistente (no se borra al limpiar)", variable=var_pers)
    chk_pers.grid(row=5, column=1, sticky="w", padx=5, pady=2)

    def guardar():
        nombre = ent_nombre.get().strip()
        if not nombre:
            messagebox.showwarning("Atención", "El campo debe tener un nombre.")
            return
        nuevo_c = {
            "nombre": nombre,
            "tipo": cmb_tipo.get(),
            "validacion": cmb_val.get(),
            "lista": cmb_lista.get(),
            "obligatorio": var_obl.get(),
            "persistente": var_pers.get()
        }
        if nuevo:
            config.setdefault("campos", []).append(nuevo_c)
        else:
            config["campos"][index] = nuevo_c
        guardar_config()
        construir_gestor_campos()
        construir_formulario()
        win.destroy()
        # si es combo y no tiene lista, ofrecer abrir gestor de listas
        if nuevo_c["tipo"] == "combo" and not nuevo_c["lista"]:
            if messagebox.askyesno("Lista vacía", "Este combo no tiene lista asignada. ¿Abrir gestor de listas para crear/editar?"):
                focus_lista_from_form("")

    ttk.Button(win, text="Guardar", command=guardar).grid(row=6, column=0, columnspan=2, pady=10)

# ----------------------------
# Frames para pestañas (ya creados)
# ----------------------------
frame_campos = ttk.Frame(tab_campos, padding=8)
frame_campos.pack(fill="both", expand=True)
frame_listas = ttk.Frame(tab_listas, padding=8)
frame_listas.pack(fill="both", expand=True)

# Construir UIs iniciales
construir_formulario()
construir_gestor_campos()
construir_gestor_listas()

# Botón de refresco manual (opcional)
#btn_frame = ttk.Frame(root)
#btn_frame.pack(fill="x", padx=8, pady=4)
#ttk.Button(btn_frame, text="Refrescar UI", command=lambda: (construir_gestor_campos(), construir_gestor_listas(), construir_formulario())).pack(side="right")

root.mainloop()
