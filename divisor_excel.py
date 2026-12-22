# -*- coding: utf-8 -*-
"""
Divisor de Excel
----------------
Abre un Excel, marca con un clic las columnas donde buscar, escribe qué términos
van a cada hoja y genera un Excel nuevo: una hoja por búsqueda y otra con el resto.

Requisitos: Python 3.8 o superior. La librería openpyxl se instala sola si falta.
El archivo original nunca se modifica y los datos no salen del ordenador.
"""
import copy
import datetime as dt
import os
import queue
import re
import subprocess
import sys
import threading
import tkinter as tk
import unicodedata
from tkinter import filedialog, messagebox, ttk
from tkinter import font as tkfont

try:
    import openpyxl
except ImportError:
    openpyxl = None


# ---------------------------------------------------------------- lógica ----

MODOS = {
    "Contiene el texto": "contiene",
    "Empieza por el texto": "empieza",
    "Es exactamente el texto": "igual",
}


def a_texto(valor):
    """Convierte el valor de una celda en el texto que se ve en Excel."""
    if valor is None:
        return ""
    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))
    if isinstance(valor, dt.datetime):
        if valor.time() == dt.time(0):
            return valor.strftime("%d/%m/%Y")
        return valor.strftime("%d/%m/%Y %H:%M")
    if isinstance(valor, dt.date):
        return valor.strftime("%d/%m/%Y")
    return str(valor)


def normaliza(valor):
    """Sin mayúsculas, acentos ni espacios sobrantes: 'C50', 'c50 ' son iguales."""
    texto = unicodedata.normalize("NFD", a_texto(valor))
    texto = "".join(c for c in texto if not unicodedata.combining(c))
    return " ".join(texto.casefold().split())


def separa_terminos(texto):
    """'C50, c53' -> ['C50', 'c53'] (separados por coma, punto y coma o línea)."""
    return [t.strip() for t in re.split(r"[,;\n]+", texto) if t.strip()]


def coincide(celdas, terminos, todos, modo):
    """celdas y terminos ya normalizados."""
    def esta(t):
        if modo == "igual":
            return any(c == t for c in celdas)
        if modo == "empieza":
            return any(c.startswith(t) for c in celdas)
        return any(t in c for c in celdas)
    return (all if todos else any)(esta(t) for t in terminos)


def clasifica(filas, columnas, grupos, modo="contiene", solo_primera=False):
    """
    filas:    lista de (numero_de_fila, [valores])
    columnas: índices (desde 0) de las columnas donde buscar
    grupos:   lista de {"terminos": [...], "todos": bool}
    Devuelve (listas de números de fila por grupo, resto, filas en varias hojas)
    """
    buscados = [([normaliza(t) for t in g["terminos"]], g["todos"]) for g in grupos]
    resultado = [[] for _ in grupos]
    resto, repetidas = [], 0
    for numero, valores in filas:
        celdas = [normaliza(valores[c]) for c in columnas if c < len(valores)]
        veces = 0
        for i, (terminos, todos) in enumerate(buscados):
            if coincide(celdas, terminos, todos, modo):
                resultado[i].append(numero)
                veces += 1
                if solo_primera:
                    break
        if not veces:
            resto.append(numero)
        elif veces > 1:
            repetidas += 1
    return resultado, resto, repetidas


def detecta_cabecera(hoja):
    """Primera fila que parece la de títulos (salta títulos sueltos encima)."""
    cuentas = [
        sum(v is not None and str(v).strip() != "" for v in fila)
        for fila in hoja.iter_rows(min_row=1, max_row=20, values_only=True)
    ]
    maximo = max(cuentas, default=0)
    for i, n in enumerate(cuentas):
        if maximo and n >= maximo * 0.6:
            return i + 1
    return 1


def lee_filas(hoja, cabecera):
    """Filas con datos por debajo de la cabecera; ignora las vacías."""
    return [
        (n, list(fila))
        for n, fila in enumerate(
            hoja.iter_rows(min_row=cabecera + 1, values_only=True), cabecera + 1)
        if any(v is not None and str(v).strip() != "" for v in fila)
    ]


def nombre_hoja(deseado, usados):
    """Nombre válido para Excel: máx. 31 caracteres, sin símbolos prohibidos ni repetir."""
    base = re.sub(r"[\[\]:*?/\\\x00-\x1f]", " ", deseado).strip().strip("'") or "Hoja"
    base = base[:31].strip()
    nombre, n = base, 2
    while nombre.casefold() in usados:
        sufijo = " (%d)" % n
        nombre, n = base[:31 - len(sufijo)] + sufijo, n + 1
    usados.add(nombre.casefold())
    return nombre


def guarda(origen, cabecera, secciones, ruta):
    """secciones: lista de (nombre, [números de fila]). Conserva formatos y anchos."""
    libro = openpyxl.Workbook()
    libro.remove(libro.active)
    usados, estilos = set(), {}
    ultima = openpyxl.utils.get_column_letter(max(origen.max_column, 1))

    def copia_fila(numero, destino, fila_destino):
        for col in range(1, origen.max_column + 1):
            celda = origen.cell(numero, col)
            if celda.value is None and not celda.has_style:
                continue
            nueva = destino.cell(fila_destino, col)
            nueva.value = celda.value
            # Un texto que empieza por "=" debe seguir siendo texto, no fórmula
            if isinstance(celda.value, str) and celda.value.startswith("="):
                nueva.data_type = "s"
            if celda.has_style:
                clave = celda.style_id
                if clave not in estilos:
                    nueva.font = copy.copy(celda.font)
                    nueva.fill = copy.copy(celda.fill)
                    nueva.border = copy.copy(celda.border)
                    nueva.alignment = copy.copy(celda.alignment)
                    nueva.number_format = celda.number_format
                    estilos[clave] = copy.copy(nueva._style)
                else:
                    nueva._style = copy.copy(estilos[clave])

    for nombre, numeros in secciones:
        hoja = libro.create_sheet(nombre_hoja(nombre, usados))
        for letra, dim in origen.column_dimensions.items():
            nueva = hoja.column_dimensions[letra]
            nueva.width, nueva.hidden = dim.width, dim.hidden
            nueva.min, nueva.max = dim.min, dim.max
        copia_fila(cabecera, hoja, 1)
        for i, numero in enumerate(numeros, 2):
            copia_fila(numero, hoja, i)
        hoja.freeze_panes = "A2"
        hoja.auto_filter.ref = "A1:%s%d" % (ultima, len(numeros) + 1)
    libro.save(ruta)


# --------------------------------------------------------------- ventana ----

FONDO, TINTA, SUAVE, LINEA = "#ffffff", "#16181d", "#5d6470", "#d9dce1"
ACENTO, MARCADA = "#0b5cad", "#d7e8fa"
FILAS_VISTA, ALTO = 40, 25


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Divisor de Excel")
        self.geometry("1100x780")
        self.minsize(820, 620)
        self.configure(bg=FONDO)

        self.libro = self.hoja = self.ruta = None
        self.filas, self.titulos, self.bordes = [], [], []
        self.columnas = set()
        self.grupos = []
        self.pendiente = None
        self.ocupado = False
        self.cola = queue.Queue()

        self._estilo()
        self._monta()
        self.nuevo_grupo()
        self.nuevo_grupo()
        self.dibuja()

    # --- construcción ---
    def _estilo(self):
        self.fuente = tkfont.nametofont("TkDefaultFont").copy()
        self.fuente.configure(size=10)
        self.negrita = self.fuente.copy()
        self.negrita.configure(weight="bold")
        self.titulo = self.fuente.copy()
        self.titulo.configure(size=12, weight="bold")
        s = ttk.Style(self)
        s.theme_use("clam")
        s.configure(".", background=FONDO, foreground=TINTA, font=self.fuente)
        s.configure("TButton", padding=(12, 6), background="#eceef1", borderwidth=0)
        s.map("TButton", background=[("active", "#dfe2e7")])
        s.configure("P.TButton", background=ACENTO, foreground="white", font=self.negrita)
        s.map("P.TButton", background=[("disabled", "#a9b4c0"), ("active", "#084a8c")],
              foreground=[("disabled", "white")])
        s.configure("T.TLabel", font=self.titulo)
        s.configure("S.TLabel", foreground=SUAVE)
        s.configure("N.TLabel", foreground=ACENTO, font=self.negrita)
        for w in ("TEntry", "TCombobox", "TSpinbox"):
            s.configure(w, padding=5, fieldbackground="white")
        s.map("TCombobox", fieldbackground=[("readonly", "white")],
              selectbackground=[("readonly", "white")],
              selectforeground=[("readonly", TINTA)])

    def _monta(self):
        m = ttk.Frame(self, padding=16)
        m.pack(fill="both", expand=True)
        m.columnconfigure(0, weight=1)
        m.rowconfigure(2, weight=1)

        # 1. archivo
        f = ttk.Frame(m)
        f.grid(row=0, column=0, sticky="ew")
        f.columnconfigure(1, weight=1)
        self.b_abrir = ttk.Button(f, text="Abrir Excel…", style="P.TButton", command=self.abrir)
        self.b_abrir.grid(row=0, column=0)
        self.v_archivo = tk.StringVar(value="Ningún archivo abierto")
        ttk.Label(f, textvariable=self.v_archivo).grid(row=0, column=1, sticky="w", padx=12)
        ttk.Label(f, text="Hoja").grid(row=0, column=2, padx=(0, 6))
        self.c_hoja = ttk.Combobox(f, state="disabled", width=22)
        self.c_hoja.grid(row=0, column=3)
        self.c_hoja.bind("<<ComboboxSelected>>", lambda e: self.elige_hoja())
        ttk.Label(f, text="Fila de títulos").grid(row=0, column=4, padx=(14, 6))
        self.v_cab = tk.StringVar(value="1")
        self.s_cab = ttk.Spinbox(f, from_=1, to=999, width=5, textvariable=self.v_cab,
                                 command=self.cambia_cabecera, state="disabled")
        self.s_cab.grid(row=0, column=5)
        self.s_cab.bind("<Return>", lambda e: self.cambia_cabecera())
        self.s_cab.bind("<FocusOut>", lambda e: self.cambia_cabecera())

        # 2. columnas
        f = ttk.Frame(m)
        f.grid(row=1, column=0, sticky="ew", pady=(16, 6))
        ttk.Label(f, text="Haz clic en las columnas donde buscar", style="T.TLabel").pack(side="left")
        self.v_cols = tk.StringVar()
        ttk.Label(f, textvariable=self.v_cols, style="N.TLabel").pack(side="left", padx=12)
        ttk.Button(f, text="Quitar selección", command=self.limpia_columnas).pack(side="right")

        f = ttk.Frame(m)
        f.grid(row=2, column=0, sticky="nsew")
        f.columnconfigure(0, weight=1)
        f.rowconfigure(0, weight=1)
        self.lienzo = tk.Canvas(f, bg="white", height=200, highlightthickness=1,
                                highlightbackground=LINEA)
        self.lienzo.grid(row=0, column=0, sticky="nsew")
        sy = ttk.Scrollbar(f, command=self.lienzo.yview)
        sx = ttk.Scrollbar(f, orient="horizontal", command=self.lienzo.xview)
        sy.grid(row=0, column=1, sticky="ns")
        sx.grid(row=1, column=0, sticky="ew")
        self.lienzo.configure(xscrollcommand=sx.set, yscrollcommand=sy.set)
        self.lienzo.bind("<Button-1>", self.clic_columna)
        self._rueda(self.lienzo, True)

        # 3. búsquedas
        f = ttk.Frame(m)
        f.grid(row=3, column=0, sticky="ew", pady=(16, 4))
        ttk.Label(f, text="Qué va en cada hoja", style="T.TLabel").pack(side="left")
        ttk.Label(f, text="Separa los términos con comas: C50, C53", style="S.TLabel").pack(side="left", padx=12)
        ttk.Button(f, text="+ Añadir hoja", command=self.nuevo_grupo).pack(side="right")

        caja = ttk.Frame(m)
        caja.grid(row=4, column=0, sticky="ew")
        caja.columnconfigure(0, weight=1)
        self.c_grupos = tk.Canvas(caja, bg=FONDO, height=110, highlightthickness=0)
        self.c_grupos.grid(row=0, column=0, sticky="ew")
        self.sg = ttk.Scrollbar(caja, command=self.c_grupos.yview)
        self.c_grupos.configure(yscrollcommand=self.sg.set)
        self.f_grupos = ttk.Frame(self.c_grupos)
        self.f_grupos.columnconfigure(1, weight=3)
        self.f_grupos.columnconfigure(3, weight=2)
        ventana = self.c_grupos.create_window(0, 0, anchor="nw", window=self.f_grupos)
        self.c_grupos.bind("<Configure>", lambda e: self.c_grupos.itemconfigure(ventana, width=e.width))
        self.f_grupos.bind("<Configure>", lambda e: self._ajusta_grupos())

        f = ttk.Frame(m)
        f.grid(row=5, column=0, sticky="ew", pady=(4, 0))
        ttk.Label(f, text="Hoja con todo lo demás").pack(side="left")
        self.v_resto = tk.StringVar(value="Resto")
        ttk.Entry(f, textvariable=self.v_resto, width=20).pack(side="left", padx=8)
        self.v_nresto = tk.StringVar()
        ttk.Label(f, textvariable=self.v_nresto, style="N.TLabel").pack(side="left")

        # 4. opciones y generar
        f = ttk.Frame(m)
        f.grid(row=6, column=0, sticky="ew", pady=(14, 0))
        ttk.Label(f, text="La celda").pack(side="left")
        self.c_modo = ttk.Combobox(f, state="readonly", values=list(MODOS), width=23)
        self.c_modo.current(0)
        self.c_modo.pack(side="left", padx=(8, 18))
        self.c_modo.bind("<<ComboboxSelected>>", lambda e: self.recuenta())
        ttk.Label(f, text="Si una fila encaja en varias hojas").pack(side="left")
        self.c_rep = ttk.Combobox(f, state="readonly", width=20,
                                  values=["Ponerla en todas", "Solo en la primera"])
        self.c_rep.current(0)
        self.c_rep.pack(side="left", padx=8)
        self.c_rep.bind("<<ComboboxSelected>>", lambda e: self.recuenta())

        f = ttk.Frame(m)
        f.grid(row=7, column=0, sticky="ew", pady=(14, 0))
        f.columnconfigure(0, weight=1)
        self.v_estado = tk.StringVar(value="Abre un Excel para empezar.")
        ttk.Label(f, textvariable=self.v_estado, style="S.TLabel").grid(row=0, column=0, sticky="w")
        self.b_generar = ttk.Button(f, text="Generar Excel dividido…", style="P.TButton",
                                    command=self.generar)
        self.b_generar.grid(row=0, column=1)

    def _rueda(self, lienzo, horizontal=False):
        def mueve(e):
            paso = -1 if (e.delta > 0 or e.num == 4) else 1
            if horizontal and e.state & 1:
                lienzo.xview_scroll(paso * 3, "units")
            else:
                lienzo.yview_scroll(paso * 2, "units")
        for ev in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            lienzo.bind(ev, mueve)

    def _ajusta_grupos(self):
        alto = self.f_grupos.winfo_reqheight()
        self.c_grupos.configure(height=min(alto, 170), scrollregion=(0, 0, 1, alto))
        if alto > 170:
            self.sg.grid(row=0, column=1, sticky="ns")
        else:
            self.sg.grid_remove()

    # --- tareas largas sin congelar la ventana ---
    def en_segundo_plano(self, texto, tarea, al_acabar):
        self.ocupado = True
        self.v_estado.set(texto)
        self.b_abrir.state(["disabled"])
        self.b_generar.state(["disabled"])
        self.configure(cursor="watch")

        def trabaja():
            try:
                self.cola.put((tarea(), None))
            except Exception as e:  # se muestra al usuario en mira()
                self.cola.put((None, e))

        def mira():
            try:
                resultado, error = self.cola.get_nowait()
            except queue.Empty:
                self.after(80, mira)
                return
            self.ocupado = False
            self.b_abrir.state(["!disabled"])
            self.b_generar.state(["!disabled"])
            self.configure(cursor="")
            al_acabar(resultado, error)

        threading.Thread(target=trabaja, daemon=True).start()
        mira()

    # --- archivo ---
    def abrir(self):
        ruta = filedialog.askopenfilename(
            title="Elige el Excel",
            filetypes=[("Excel", "*.xlsx *.xlsm *.xls"), ("Todos", "*.*")])
        if ruta:
            self.carga(ruta)

    def carga(self, ruta):
        if ruta.lower().endswith(".xls"):
            messagebox.showwarning(
                "Formato antiguo",
                "Este archivo es .xls (Excel antiguo).\n\nÁbrelo en Excel, usa "
                "Archivo > Guardar como > Libro de Excel (.xlsx) y abre aquí la copia.")
            return

        def listo(libro, error):
            if error:
                self.v_estado.set("No se pudo abrir el archivo.")
                messagebox.showerror(
                    "No se pudo abrir",
                    "Comprueba que es un Excel .xlsx sin contraseña.\n\nDetalle: %s" % error)
                return
            self.libro, self.ruta = libro, ruta
            self.v_archivo.set(os.path.basename(ruta))
            nombres = [h.title for h in libro.worksheets]
            self.c_hoja.configure(values=nombres, state="readonly")
            self.c_hoja.current(0)
            self.s_cab.state(["!disabled"])
            self.elige_hoja()

        self.en_segundo_plano(
            "Abriendo… (los archivos grandes tardan un poco)",
            lambda: openpyxl.load_workbook(ruta, data_only=True), listo)

    def elige_hoja(self):
        if self.ocupado:
            return
        self.hoja = self.libro.worksheets[self.c_hoja.current()]
        self.columnas.clear()
        self.lee(detecta_cabecera(self.hoja))
        self.lienzo.xview_moveto(0)

    def cambia_cabecera(self):
        if not self.hoja or self.ocupado:
            return
        try:
            n = max(1, min(int(self.v_cab.get()), self.hoja.max_row))
        except ValueError:
            n = self.cabecera
        if n != self.cabecera:
            self.lee(n)
        self.v_cab.set(str(n))

    def lee(self, cabecera):
        self.cabecera = cabecera
        self.v_cab.set(str(cabecera))
        self.titulos = [a_texto(c.value) for c in self.hoja[cabecera]]
        self.filas = lee_filas(self.hoja, cabecera)
        self.dibuja()
        self.recuenta()

    # --- tabla de columnas ---
    def dibuja(self):
        c = self.lienzo
        c.delete("all")
        self.bordes = [0]
        if not self.titulos:
            c.create_text(24, 24, anchor="nw", fill=SUAVE, font=self.fuente,
                          text="Aquí verás las columnas de tu Excel.")
            return
        muestra = self.filas[:FILAS_VISTA]
        alto = ALTO * (len(muestra) + 2)
        for i, titulo in enumerate(self.titulos):
            textos = [a_texto(v[i]) if i < len(v) else "" for _, v in muestra]
            textos = [" ".join(t.split())[:32] for t in textos]
            titulo = " ".join(titulo.split())[:32]
            ancho = max([self.negrita.measure(titulo)] + [self.fuente.measure(t) for t in textos])
            ancho = max(64, min(ancho, 230)) + 20
            x, x2 = self.bordes[-1], self.bordes[-1] + ancho
            marcada = i in self.columnas
            c.create_rectangle(x, 0, x2, alto, fill=MARCADA if marcada else "white", outline=LINEA)
            c.create_rectangle(x, 0, x2, ALTO, fill=ACENTO if marcada else "#eceef1", outline=LINEA)
            letra = openpyxl.utils.get_column_letter(i + 1)
            c.create_text((x + x2) / 2, ALTO / 2, text=("✓ " if marcada else "") + letra,
                          font=self.negrita, fill="white" if marcada else SUAVE)
            c.create_text(x + 8, ALTO * 1.5, anchor="w", text=titulo, font=self.negrita, fill=TINTA)
            for f, t in enumerate(textos):
                if t:
                    c.create_text(x + 8, ALTO * (f + 2.5), anchor="w", text=t,
                                  font=self.fuente, fill=TINTA)
            self.bordes.append(x2)
        for f in range(2, len(muestra) + 2):
            c.create_line(0, ALTO * f, self.bordes[-1], ALTO * f, fill=LINEA)
        c.configure(scrollregion=(0, 0, self.bordes[-1], alto))

    def clic_columna(self, evento):
        if self.ocupado:
            return
        x = self.lienzo.canvasx(evento.x)
        for i in range(len(self.titulos)):
            if self.bordes[i] <= x < self.bordes[i + 1]:
                self.columnas ^= {i}
                self.dibuja()
                self.recuenta()
                return

    def limpia_columnas(self):
        if not self.ocupado:
            self.columnas.clear()
            self.dibuja()
            self.recuenta()

    # --- búsquedas ---
    def nuevo_grupo(self):
        g = {"terminos": tk.StringVar(), "nombre": tk.StringVar(), "n": tk.StringVar()}
        p = self.f_grupos
        g["w"] = [
            ttk.Label(p, text="Buscar"),
            ttk.Entry(p, textvariable=g["terminos"]),
            ttk.Label(p, text="Nombre de la hoja (opcional)"),
            ttk.Entry(p, textvariable=g["nombre"]),
            ttk.Combobox(p, state="readonly", width=17,
                         values=["Cualquiera de ellos", "Todos a la vez"]),
            ttk.Label(p, textvariable=g["n"], style="N.TLabel", width=11, anchor="e"),
            ttk.Button(p, text="Quitar", command=lambda: self.quita_grupo(g)),
        ]
        g["modo"] = g["w"][4]
        g["modo"].current(0)
        g["modo"].bind("<<ComboboxSelected>>", lambda e: self.recuenta())
        g["terminos"].trace_add("write", lambda *a: self.recuenta())
        self.grupos.append(g)
        self.coloca_grupos()
        g["w"][1].focus_set()

    def quita_grupo(self, g):
        for w in g["w"]:
            w.destroy()
        self.grupos.remove(g)
        if not self.grupos:
            self.nuevo_grupo()
        self.coloca_grupos()
        self.recuenta()

    def coloca_grupos(self):
        for f, g in enumerate(self.grupos):
            for c, w in enumerate(g["w"]):
                w.grid(row=f, column=c, sticky="ew", padx=(0, 8), pady=3)

    def activos(self):
        lista = []
        for g in self.grupos:
            terminos = separa_terminos(g["terminos"].get())
            if terminos:
                lista.append({
                    "terminos": terminos, "todos": g["modo"].current() == 1, "n": g["n"],
                    "nombre": g["nombre"].get().strip() or " + ".join(t.upper() for t in terminos)})
        return lista

    def recuenta(self):
        """Actualiza los recuentos un momento después de la última tecla."""
        if self.pendiente:
            self.after_cancel(self.pendiente)
        self.pendiente = self.after(300, self.calcula)

    def calcula(self):
        if self.pendiente:
            self.after_cancel(self.pendiente)
        self.pendiente = None
        letras = [openpyxl.utils.get_column_letter(i + 1) for i in sorted(self.columnas)]
        self.v_cols.set("Marcadas: " + ", ".join(letras) if letras else "")
        for g in self.grupos:
            g["n"].set("")
        self.v_nresto.set("")
        if self.ocupado or not self.hoja:
            return None
        grupos = self.activos()
        if not letras or not grupos:
            falta = "marca las columnas donde buscar" if not letras else "escribe qué quieres buscar"
            self.v_estado.set("%s filas con datos. Ahora %s." % (miles(len(self.filas)), falta))
            return None
        listas, resto, repetidas = clasifica(
            self.filas, sorted(self.columnas), grupos,
            MODOS[self.c_modo.get()], self.c_rep.current() == 1)
        for g, lista in zip(grupos, listas):
            g["n"].set(cuenta(len(lista)))
        self.v_nresto.set(cuenta(len(resto)))
        texto = "%s filas con datos." % miles(len(self.filas))
        if repetidas:
            texto += " %s aparecen en más de una hoja." % cuenta(repetidas)
        self.v_estado.set(texto)
        secciones = [(g["nombre"], lista) for g, lista in zip(grupos, listas)]
        return secciones + [(self.v_resto.get().strip() or "Resto", resto)]

    # --- generar ---
    def generar(self):
        if self.ocupado:
            return
        if not self.hoja:
            messagebox.showinfo("Falta el archivo", "Primero abre un Excel.")
            return
        self.cambia_cabecera()
        secciones = self.calcula()
        if secciones is None:
            messagebox.showinfo("Falta un paso", self.v_estado.get())
            return
        base = os.path.splitext(os.path.basename(self.ruta))[0]
        ruta = filedialog.asksaveasfilename(
            title="Guardar el Excel dividido", defaultextension=".xlsx",
            initialdir=os.path.dirname(self.ruta), initialfile=base + "_dividido.xlsx",
            filetypes=[("Excel", "*.xlsx")])
        if not ruta:
            return
        if os.path.normcase(os.path.abspath(ruta)) == os.path.normcase(os.path.abspath(self.ruta)):
            messagebox.showwarning("Elige otro nombre",
                                   "Ese es el archivo original. Guarda el resultado con otro nombre.")
            return
        hoja, cabecera = self.hoja, self.cabecera

        def listo(_, error):
            if error:
                self.v_estado.set("No se guardó el archivo.")
                detalle = ("Cierra ese archivo en Excel e inténtalo otra vez."
                           if isinstance(error, PermissionError) else str(error))
                messagebox.showerror("No se pudo guardar", detalle)
                return
            self.v_estado.set("Guardado: " + ruta)
            resumen = "\n".join("%s: %s" % (n, cuenta(len(f))) for n, f in secciones)
            if messagebox.askyesno("Listo", resumen + "\n\n¿Quieres abrir el Excel ahora?"):
                abre_archivo(ruta)

        self.en_segundo_plano("Generando el Excel…",
                              lambda: guarda(hoja, cabecera, secciones, ruta), listo)


def miles(n):
    return format(n, ",").replace(",", ".")


def cuenta(n):
    return miles(n) + (" fila" if n == 1 else " filas")


def abre_archivo(ruta):
    if sys.platform.startswith("win"):
        os.startfile(ruta)
    else:
        subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", ruta])


def prepara_openpyxl():
    """Si falta openpyxl, ofrece instalarla."""
    global openpyxl
    if openpyxl:
        return True
    raiz = tk.Tk()
    raiz.withdraw()
    try:
        if not messagebox.askyesno(
                "Falta un componente",
                "Para leer Excel hace falta la librería gratuita openpyxl.\n\n"
                "¿La instalo ahora? (necesita internet solo esta vez)"):
            return False
        r = subprocess.run([sys.executable, "-m", "pip", "install", "--user", "openpyxl"],
                           capture_output=True, text=True)
        try:
            import importlib
            import site
            carpeta = site.getusersitepackages()
            if carpeta not in sys.path:
                sys.path.append(carpeta)
            importlib.invalidate_caches()
            openpyxl = importlib.import_module("openpyxl")
            return True
        except ImportError:
            messagebox.showerror(
                "No se pudo instalar",
                "Abre una terminal y escribe:\n\npython -m pip install openpyxl\n\n" + r.stderr[-400:])
            return False
    finally:
        raiz.destroy()


if __name__ == "__main__":
    if prepara_openpyxl():
        App().mainloop()
