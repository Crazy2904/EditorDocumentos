import tkinter as tk
from tkinter import ttk, messagebox, simpledialog, filedialog, StringVar, END
from tkinter import font as tkfont
import json
import os

CONFIG_FILE = "config.json"
config = {}
campos_vars = {}
campos_widgets = {}

# ====== CONFIGURACIÓN ======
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
            "output_dir": "",
            "doc_a_editar": "",
            "sobrescribir": False,
            "valores": {}
        }

def guardar_config():
    for nombre, var in campos_vars.items():
        if isinstance(campos_widgets[nombre], tk.Text):
            config["valores"][nombre] = campos_widgets[nombre].get("1.0", "end-1c")
        else:
            config["valores"][nombre] = var.get()

    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(config, f, indent=4, ensure_ascii=False)

config = cargar_config()

# ====== FUNCIÓN PRINCIPAL ======
def construir_formulario():
    for w in frame_form.winfo_children():
        w.destroy()

    def ajustar_altura(text_widget, scrollbar):
        contenido = text_widget.get("1.0", "end-1c")
        if not contenido.strip():
            text_widget.configure(height=1)
            scrollbar.grid_remove()
            return

        fuente = tkfont.Font(font=text_widget.cget("font"))
        ancho_caracter = fuente.measure("0") or 8
        ancho_pixeles = text_widget.winfo_width() or 560
        chars_por_linea = max(1, ancho_pixeles // ancho_caracter)
        lineas = sum((len(linea) // chars_por_linea) + 1 for linea in contenido.split("\n"))

        if lineas <= 3:
            text_widget.configure(height=lineas)
            scrollbar.grid_remove()
        else:
            text_widget.configure(height=3)
            scrollbar.grid()

    for idx, campo in enumerate(config.get("campos", []), start=1):
        nombre = campo["nombre"]
        obligatorio = campo.get("obligatorio", False)
        texto_lbl = nombre + (" *" if obligatorio else "")
        lbl = ttk.Label(frame_form, text=texto_lbl)
        lbl.grid(row=idx, column=0, sticky="w", padx=5, pady=4)

        inicial = config.get("valores", {}).get(nombre, "")
        var = StringVar(value=inicial)
        campos_vars[nombre] = var

        if campo.get("tipo") == "combo":
            lista_nombre = campo.get("lista", "")
            opciones = config.get("cbo_listas", {}).get(lista_nombre, [])
            widget = ttk.Combobox(frame_form, textvariable=var, values=opciones, width=70)
            widget.grid(row=idx, column=1, sticky="ew", padx=5, pady=4)
        else:
            frame_texto = ttk.Frame(frame_form)
            frame_texto.grid(row=idx, column=1, sticky="ew", padx=5, pady=4)

            scrollbar = ttk.Scrollbar(frame_texto, orient="vertical")
            widget = tk.Text(
                frame_texto,
                height=1,
                width=70,
                wrap="word",
                yscrollcommand=scrollbar.set,
                font=("Segoe UI", 10),
                relief="flat",
                bg="#f7f7f7",
                fg="#202020",
                insertbackground="#000000",
                padx=4, pady=4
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

        ttk.Button(
            frame_form,
            text="✎",
            width=3,
            command=lambda i=idx-1: editar_campo_dialog(index=i, nuevo=False)
        ).grid(row=idx, column=2, sticky="w", padx=4)

    last_row = len(config.get("campos", [])) + 2
    ttk.Button(frame_form, text="Generar Documento", command=generar).grid(row=last_row, column=1, sticky="e", padx=6, pady=8)
    ttk.Button(frame_salida, text="Actualizar documento", command=actualizar_documento).pack(anchor="nw", padx=10, pady=6)
    ttk.Button(frame_form, text="Limpiar (no persistentes)", command=lambda: limpiar_campos()).grid(row=last_row, column=2, sticky="w", padx=6, pady=8)

    frame_form.columnconfigure(1, weight=1)

# ====== GESTOR DE LISTAS ======
def construir_gestor_listas():
    for w in frame_listas.winfo_children():
        w.destroy()

    lbl_listas = ttk.Label(frame_listas, text="Lista:")
    lbl_listas.grid(row=0, column=0, sticky="w", padx=5, pady=6)

    cbo_listas_var = StringVar()
    cbo_listas = ttk.Combobox(frame_listas, textvariable=cbo_listas_var, values=list(config.get("cbo_listas", {}).keys()), state="readonly", width=40)
    cbo_listas.grid(row=0, column=1, sticky="ew", padx=5, pady=6)

    tree = ttk.Treeview(frame_listas, columns=("valor",), show="headings", height=12)
    tree.heading("valor", text="Valores de la lista")
    tree.column("valor", width=350)
    tree.grid(row=1, column=0, columnspan=3, sticky="nsew", padx=5, pady=6)

    scrollbar = ttk.Scrollbar(frame_listas, orient="vertical", command=tree.yview)
    tree.configure(yscrollcommand=scrollbar.set)
    scrollbar.grid(row=1, column=3, sticky="ns")

    lbl_new_val = ttk.Label(frame_listas, text="Valor a agregar:")
    lbl_new_val.grid(row=2, column=0, sticky="e", padx=5, pady=6)

    new_val_var = StringVar()
    ent_new = ttk.Entry(frame_listas, textvariable=new_val_var, width=40)
    ent_new.grid(row=2, column=1, sticky="ew", padx=5, pady=6)

    def agregar_valor():
        lista_sel = cbo_listas_var.get()
        val = new_val_var.get().strip()
        if not lista_sel or not val:
            return
        if val not in config["cbo_listas"].get(lista_sel, []):
            config["cbo_listas"].setdefault(lista_sel, []).append(val)
            guardar_config()
            actualizar_tabla()
            new_val_var.set("")

    def eliminar_valor():
        lista_sel = cbo_listas_var.get()
        if not lista_sel:
            return
        sel = tree.selection()
        if not sel:
            return
        valor = tree.item(sel[0], "values")[0]
        config["cbo_listas"][lista_sel].remove(valor)
        guardar_config()
        actualizar_tabla()

    def actualizar_tabla(*_):
        tree.delete(*tree.get_children())
        lista_sel = cbo_listas_var.get()
        if lista_sel in config.get("cbo_listas", {}):
            for v in config["cbo_listas"][lista_sel]:
                tree.insert("", "end", values=(v,))

    ttk.Button(frame_listas, text="Agregar", command=agregar_valor).grid(row=2, column=2, sticky="w", padx=5)
    ttk.Button(frame_listas, text="Eliminar seleccionado", command=eliminar_valor).grid(row=3, column=1, sticky="w", padx=5, pady=6)

    cbo_listas_var.trace_add("write", actualizar_tabla)
    frame_listas.columnconfigure(1, weight=1)

# ====== LIMPIAR CAMPOS ======
def limpiar_campos():
    for nombre, widget in campos_widgets.items():
        if isinstance(widget, tk.Text):
            widget.delete("1.0", END)
        else:
            widget.set("") if isinstance(widget, ttk.Combobox) else campos_vars[nombre].set("")

# ====== EVENTOS Y GUI ======
def generar():
    guardar_config()
    messagebox.showinfo("Generar", "Documento generado correctamente (simulado).")

def actualizar_documento():
    messagebox.showinfo("Actualizar", "Documento actualizado (simulado).")

def editar_campo_dialog(index, nuevo):
    messagebox.showinfo("Editar", f"Editar campo #{index}")

# ====== MAIN WINDOW ======
root = tk.Tk()
root.title("Gestor de Actas Mejorado")
root.state("zoomed")
root.protocol("WM_DELETE_WINDOW", lambda: (guardar_config(), root.destroy()))

notebook = ttk.Notebook(root)
notebook.pack(fill="both", expand=True)

frame_form = ttk.Frame(notebook)
frame_listas = ttk.Frame(notebook)
frame_salida = ttk.Frame(notebook)

notebook.add(frame_form, text="Formulario")
notebook.add(frame_listas, text="Listas (Combos)")
notebook.add(frame_salida, text="Salida")

construir_formulario()
construir_gestor_listas()

root.mainloop()
