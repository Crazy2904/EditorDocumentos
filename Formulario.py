import os
import re
import json
import subprocess
import sys
from tkinter import (
    Tk, Label, Entry, Button, StringVar, Toplevel,
    messagebox, END, Listbox, BooleanVar, filedialog
)
from tkinter import ttk, simpledialog
from docxtpl import DocxTemplate
from jinja2 import Template, exceptions as jinja_exceptions
from docx import Document

CONFIG_FILE = "config.json"
config = {}

# ------------------- UTILIDADES -------------------

def cargar_config():
    global config
    if os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            config = json.load(f)
    else:
        config = {"plantillas": [], "campos": [], "cbo_listas": {}, "output_name": "Documento.docx", "valores": {}}
    return config

def guardar_config():
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(config, f, indent=4, ensure_ascii=False)

def limpiar_nombre_archivo(nombre):
    return re.sub(r'[<>:"/\\|?*]', "_", nombre)

def make_safe_key(key):
    return re.sub(r'\W|^(?=\d)', '_', key)

# ------------------- VALIDACIÓN -------------------

def validar_valor(valor, validacion):
    if not validacion or validacion == "libre":
        return True
    if validacion == "numeros":
        return valor.isdigit()
    if validacion == "letras":
        return valor.replace(" ", "").isalpha()
    if validacion == "dinero":
        try:
            valor_norm = valor.replace(",", "")
            float(valor_norm)
            return True
        except:
            return False
    return True

def formatear_dinero(valor):
    try:
        valor_norm = valor.replace(",", "")
        num = float(valor_norm)
        return f"{num:,.2f}"
    except:
        return valor

# ------------------- GENERAR DOCUMENTO -------------------

def generar():
    plantilla = plantilla_var.get()
    if not plantilla:
        messagebox.showwarning("Atención", "Debes seleccionar una plantilla.")
        return

    datos_original = {}
    for campo_cfg in config["campos"]:
        nombre = campo_cfg["nombre"]
        valor = entradas[nombre].get()
        if campo_cfg.get("obligatorio") and not valor.strip():
            messagebox.showwarning("Atención", f"El campo obligatorio '{nombre}' está vacío.")
            return
        if not validar_valor(valor, campo_cfg.get("validacion")):
            messagebox.showwarning("Atención", f"El valor en '{nombre}' no es válido para el tipo {campo_cfg.get('validacion')}.")
            return
        if campo_cfg.get("validacion") == "dinero":
            valor = formatear_dinero(valor)
        datos_original[nombre] = valor

    config["valores"] = datos_original
    guardar_config()

    context = {make_safe_key(c["nombre"]): v for c, v in zip(config["campos"], datos_original.values())}
    context['data'] = datos_original

    try:
        doc = DocxTemplate(plantilla)
        doc.render(context)

        output_tpl = config.get("output_name", "Documento_generado.docx")
        tpl = Template(output_tpl)
        raw_output = tpl.render({'data': datos_original, **context})
        outname = limpiar_nombre_archivo(raw_output)
        carpeta = os.path.dirname(plantilla) or os.getcwd()
        salida = os.path.join(carpeta, outname)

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

# ------------------- CAMPOS -------------------

def limpiar_campos():
    for campo in config["campos"]:
        if not campo.get("persistente"):
            entradas[campo["nombre"]].set("")

def gestor_campos():
    win = Toplevel(root)
    win.title("Gestor de Campos")

    tree = ttk.Treeview(win, columns=("Tipo", "Validación", "Lista", "Obligatorio", "Persistente"), show="headings")
    for col in ("Tipo", "Validación", "Lista", "Obligatorio", "Persistente"):
        tree.heading(col, text=col)
    tree.grid(row=0, column=0, columnspan=4, padx=10, pady=10)

    for c in config["campos"]:
        tree.insert("", END, iid=c["nombre"], values=(c["tipo"], c.get("validacion"), c.get("lista"), c.get("obligatorio"), c.get("persistente")))

    def editar():
        seleccion = tree.selection()
        if not seleccion:
            return
        nombre = seleccion[0]
        campo = next((c for c in config["campos"] if c["nombre"] == nombre), None)
        if not campo:
            return

        edit_win = Toplevel(win)
        edit_win.title(f"Editar Campo: {nombre}")

        Label(edit_win, text="Nombre:").grid(row=0, column=0, sticky="w")
        nombre_var = StringVar(value=campo["nombre"])
        Entry(edit_win, textvariable=nombre_var).grid(row=0, column=1)

        Label(edit_win, text="Tipo:").grid(row=1, column=0, sticky="w")
        tipo_var = StringVar(value=campo["tipo"])
        ttk.Combobox(edit_win, textvariable=tipo_var, values=["text", "combo"]).grid(row=1, column=1)

        Label(edit_win, text="Validación:").grid(row=2, column=0, sticky="w")
        validacion_var = StringVar(value=campo.get("validacion") or "")
        ttk.Combobox(edit_win, textvariable=validacion_var, values=["", "numeros", "letras", "libre", "dinero"]).grid(row=2, column=1)

        Label(edit_win, text="Lista:").grid(row=3, column=0, sticky="w")
        lista_var = StringVar(value=campo.get("lista") or "")
        ttk.Combobox(edit_win, textvariable=lista_var, values=[""] + list(config["cbo_listas"].keys())).grid(row=3, column=1)

        obligatorio_var = BooleanVar(value=campo.get("obligatorio", False))
        Check = ttk.Checkbutton(edit_win, text="Obligatorio", variable=obligatorio_var)
        Check.grid(row=4, column=0, sticky="w")

        persistente_var = BooleanVar(value=campo.get("persistente", False))
        Check2 = ttk.Checkbutton(edit_win, text="Persistente", variable=persistente_var)
        Check2.grid(row=4, column=1, sticky="w")

        def guardar_cambios():
            campo["nombre"] = nombre_var.get()
            campo["tipo"] = tipo_var.get()
            campo["validacion"] = validacion_var.get() or None
            campo["lista"] = lista_var.get() or None
            campo["obligatorio"] = obligatorio_var.get()
            campo["persistente"] = persistente_var.get()
            guardar_config()
            win.destroy()
            gestor_campos()

        Button(edit_win, text="Guardar", command=guardar_cambios).grid(row=5, column=0, columnspan=2)

    Button(win, text="Editar campo", command=editar).grid(row=1, column=0, padx=5, pady=5)

def gestor_listas():
    win = Toplevel(root)
    win.title("Gestor de Listas")

    lista_listas = Listbox(win, width=40, height=15)  # más ancho
    lista_listas.grid(row=0, column=0, rowspan=6, padx=10, pady=10)

    def actualizar_listas():
        lista_listas.delete(0, END)
        for l in config["cbo_listas"].keys():
            lista_listas.insert(END, l)

    actualizar_listas()

# ------------------- INTERFAZ PRINCIPAL -------------------

def construir_formulario():
    global root, plantilla_var, entradas
    root = Tk()
    root.title("Generador de Documentos")

    tab_control = ttk.Notebook(root)
    tab_form = ttk.Frame(tab_control)
    tab_config = ttk.Frame(tab_control)
    tab_control.add(tab_form, text="Formulario")
    tab_control.add(tab_config, text="Configuración")
    tab_control.pack(expand=1, fill="both")

    plantilla_var = StringVar(value=config["plantillas"][0] if config["plantillas"] else "")
    ttk.Entry(tab_form, textvariable=plantilla_var, width=50).grid(row=0, column=0, padx=5, pady=5)
    Button(tab_form, text="...", command=lambda: plantilla_var.set(filedialog.askopenfilename())).grid(row=0, column=1)

    entradas = {}
    for i, campo in enumerate(config["campos"], start=1):
        Label(tab_form, text=campo["nombre"]).grid(row=i, column=0, sticky="w")
        var = StringVar(value=config.get("valores", {}).get(campo["nombre"], ""))
        if campo["tipo"] == "text":
            Entry(tab_form, textvariable=var, width=40).grid(row=i, column=1)
        elif campo["tipo"] == "combo":
            ttk.Combobox(tab_form, textvariable=var, values=config["cbo_listas"].get(campo["lista"], []), width=37).grid(row=i, column=1)
        entradas[campo["nombre"]] = var

    Button(tab_form, text="Generar", command=generar).grid(row=len(config["campos"]) + 1, column=0, pady=10)
    Button(tab_form, text="Limpiar", command=limpiar_campos).grid(row=len(config["campos"]) + 1, column=1, pady=10)

    Button(tab_config, text="Gestor de Campos", command=gestor_campos).grid(row=0, column=0, padx=10, pady=10)
    Button(tab_config, text="Gestor de Listas", command=gestor_listas).grid(row=0, column=1, padx=10, pady=10)

    root.mainloop()

# ------------------- MAIN -------------------

if __name__ == "__main__":
    cargar_config()
    construir_formulario()
