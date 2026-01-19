#proyecto_codebook_69

import tkinter as tk
from tkinter import messagebox, filedialog, Toplevel
import re
import os
from datetime import datetime
import csv

# Opcional Pillow para thumbnails
try:
    from PIL import Image, ImageTk
    PIL = True
except Exception:
    PIL = False

# ----------------- Configuraciones visuales y constantes -----------------
W, H = 1100, 700
SIDEBAR_W = 260
TITLE_COLOR_CODE = "#000000"
TITLE_COLOR_BOOK = "#C68DE7"
BUTTON_COLOR = "#A266C2"
BUTTON_FG = "white"
BG = "white"
SIDEBAR_BG = "#F8F5FB"
SUB_GREY = "#6b6b6b"
ADMIN_PASSWORD = "1234"

# Archivos CSV
EXCEL_USERS = "usuarios.csv"
EXCEL_LOGS = "logs_acceso.csv"

IMAGE_DEFAULT = None

# ----------------- Datos en memoria -----------------
USERS = {}   # boleta -> password (se carga desde Excel)
BOOKS = []
APARTADOS = []
REPORTS = []

# ----------------- Funciones CSV (alternativa a Excel) -----------------
def inicializar_excel_usuarios():
    """Crea o carga el archivo de usuarios (estudiantes y admins)"""
    if not os.path.exists(EXCEL_USERS):
        with open(EXCEL_USERS, 'w', newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            writer.writerow(["Tipo", "Boleta/Usuario", "Contraseña", "Fecha_Registro"])
            writer.writerow(["Admin", "admin", ADMIN_PASSWORD, datetime.now().strftime("%Y-%m-%d %H:%M:%S")])
    
    # Cargar usuarios en memoria
    USERS.clear()
    with open(EXCEL_USERS, 'r', newline='', encoding='utf-8') as f:
        reader = csv.DictReader(f)
        for row in reader:
            if row.get("Boleta/Usuario") and row.get("Contraseña"):
                USERS[row["Boleta/Usuario"]] = row["Contraseña"]

def guardar_usuario_excel(tipo, usuario, password):
    """Guarda un nuevo usuario en el CSV"""
    fecha = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(EXCEL_USERS, 'a', newline='', encoding='utf-8') as f:
        writer = csv.writer(f)
        writer.writerow([tipo, usuario, password, fecha])
    # Actualizar memoria
    USERS[usuario] = password

def inicializar_excel_logs():
    """Crea o carga el archivo de logs de acceso"""
    if not os.path.exists(EXCEL_LOGS):
        with open(EXCEL_LOGS, 'w', newline='', encoding='utf-8') as f:
            writer = csv.writer(f)
            writer.writerow(["Tipo_Usuario", "Usuario", "Accion", "Fecha_Hora", "Detalles"])

def registrar_log(tipo_usuario, usuario, accion, detalles=""):
    """Registra una acción en el log de CSV"""
    fecha_hora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with open(EXCEL_LOGS, 'a', newline='', encoding='utf-8') as f:
        writer = csv.writer(f)
        writer.writerow([tipo_usuario, usuario, accion, fecha_hora, detalles])

# ----------------- Semilla inicial de libros -----------------
def seed_books():
    if not BOOKS:
        BOOKS.extend([
            {"id":1,"titulo":"Cálculo I","autor":"Larson","anio":"2018","genero":"Matemáticas",
             "resumen":"(Introduce resumen aquí)","imagen_path":"","copies":3,"disponible":True,"actualizado":True},
            {"id":2,"titulo":"Física Moderna","autor":"Serway","anio":"2019","genero":"Física",
             "resumen":"(Introduce resumen aquí)","imagen_path":"","copies":2,"disponible":True,"actualizado":True},
            {"id":3,"titulo":"Programación en Python","autor":"Autor D","anio":"2021","genero":"Programación",
             "resumen":"(Introduce resumen aquí)","imagen_path":"","copies":4,"disponible":True,"actualizado":True},
        ])

_next_book_id = 1

def inicializar_app():
    """Inicializa Excel y datos"""
    global _next_book_id
    inicializar_excel_usuarios()
    inicializar_excel_logs()
    seed_books()
    _next_book_id = max([b["id"] for b in BOOKS]) + 1 if BOOKS else 1

# ----------------- Validaciones -----------------
def validar_boleta(boleta):
    if not boleta.isdigit(): return False
    if len(boleta) != 10: return False
    prefijo = boleta[:4]
    if prefijo not in ("2024","2025","2026"): return False
    if boleta[4:7] != "090": return False
    ult = boleta[7:]
    if not ult.isdigit(): return False
    v = int(ult)
    return 1 <= v <= 960

def validar_contrasena(pw):
    if len(pw) < 7:
        return False, "La contraseña debe tener al menos 7 caracteres."
    if not re.search(r"[A-Z]", pw):
        return False, "La contraseña debe contener al menos una letra mayúscula."
    if not re.search(r"[a-z]", pw):
        return False, "La contraseña debe contener al menos una letra minúscula."
    if not re.search(r"[0-9]", pw):
        return False, "La contraseña debe contener al menos un número."
    return True, ""

# ----------------- Util imagenes -----------------
def load_thumb(path, w=120, h=160):
    if not path: return None
    if not os.path.exists(path): return None
    try:
        if PIL:
            img = Image.open(path)
            img.thumbnail((w,h))
            return ImageTk.PhotoImage(img)
        else:
            return tk.PhotoImage(file=path)
    except Exception:
        return None

# ----------------- ROOT -----------------
root = tk.Tk()
root.title("CodeBook")
root.geometry(f"{W}x{H}")
root.configure(bg=BG)
root.resizable(False, False)

CURRENT_USER = {"boleta": None}

# ----------------- Funciones de ayuda negocio -----------------
def find_book_by_title(title):
    for b in BOOKS:
        if b["titulo"] == title:
            return b
    return None

def decrease_copy(book):
    if book["copies"] > 0:
        book["copies"] -= 1
    book["disponible"] = (book["copies"] > 0)

def increase_copy(book):
    book["copies"] += 1
    book["disponible"] = True

def add_apartado(boleta, titulo):
    APARTADOS.append({"boleta":boleta,"titulo":titulo,"fecha_confirmacion":datetime.now().isoformat(timespec="seconds")})

def add_report(report):
    REPORTS.append(report)

def enviar_reporte_estudiante(boleta, tipo, descripcion):
    reporte = {
    "de": "Estudiante",
    "boleta": boleta,
    "tipo": tipo,
    "descripcion": descripcion,
    "fecha": datetime.now().isoformat(timespec="seconds")}
    add_report(reporte)
    registrar_log("Estudiante", boleta, "Envió reporte", f"Tipo: {tipo}")
    return True

def add_book_mem(titulo, autor, anio, genero, resumen, imagen_path, copies, actualizado=True):
    global _next_book_id
    bk = {"id": _next_book_id, "titulo":titulo, "autor":autor, "anio":anio,
          "genero":genero, "resumen":resumen, "imagen_path":imagen_path,
          "copies": int(copies), "disponible": int(copies)>0, "actualizado": actualizado}
    BOOKS.append(bk)
    _next_book_id += 1
    return bk

# ----------------- Bienvenida -----------------
def ventana_bienvenida():
    win = Toplevel(root)
    win.title("Bienvenido a CodeBook")
    win.geometry(f"{W}x{H}")
    win.configure(bg="#F8F7FB")
    win.protocol("WM_DELETE_WINDOW", root.destroy)

    title_frame = tk.Frame(win, bg="#F8F7FB")
    title_frame.pack(pady=30)
    tk.Label(title_frame, text="Code", font=("Helvetica", 56, "bold"), fg=TITLE_COLOR_CODE, bg="#F8F7FB").pack(side="left")
    tk.Label(title_frame, text="Book", font=("Helvetica", 56, "bold"), fg=TITLE_COLOR_BOOK, bg="#F8F7FB").pack(side="left")

    canvas = tk.Canvas(win, width=500, height=300, bg="#F8F7FB", highlightthickness=0)
    canvas.pack()
    def draw_open_book(c,x,y,w,h):
        c.create_rectangle(x,y,x+w,y+h, fill="#F5F2FB", outline="")
        c.create_polygon(x+10,y+10, x+w*0.48,y+4, x+w*0.48,y+h-4, x+10,y+h-10, fill="#FFFDFC", outline="")
        c.create_polygon(x+w*0.52,y+4, x+w-10,y+10, x+w-10,y+h-10, x+w*0.52,y+h-4, fill="#FFFDFC", outline="")
        c.create_polygon(x-2,y-4, x+w*0.5-6,y-10, x+w*0.5-6,y+h+10, x-2,y+h+6, fill="#EADCF7", outline="")
        c.create_polygon(x+w*0.5+6,y-10, x+w+2,y-4, x+w+2,y+h+6, x+w*0.5+6,y+h+10, fill="#D6B8F0", outline="")
        c.create_rectangle(x+w*0.48,y+6, x+w*0.52,y+h-6, fill="#B78EE0", outline="")
    draw_open_book(canvas, 40, 20, 420, 240)

    tk.Label(win, text="Bienvenido a Code Book", font=("Helvetica", 20), fg=SUB_GREY, bg="#F8F7FB").pack(pady=12)

    btn_frame = tk.Frame(win, bg="#F8F7FB")
    btn_frame.pack(pady=16)
    def continuar():
        win.destroy()
        ventana_roles()
    tk.Button(btn_frame, text="Continuar", bg=BUTTON_COLOR, fg=BUTTON_FG, width=20, height=2, command=continuar).pack(side="left", padx=10)
    tk.Button(btn_frame, text="Salir", bg="#DDDDDD", width=12, command=root.destroy).pack(side="left", padx=10)

# ----------------- Ventana Roles -----------------
def ventana_roles():
    win = Toplevel(root)
    win.title("Seleccionar rol")
    win.geometry(f"{800}x{520}")
    win.configure(bg=BG)
    win.transient(root)

    tk.Label(win, text="Elige tu rol", font=("Helvetica", 34, "bold"), bg=BG).pack(pady=30)

    frame = tk.Frame(win, bg=BG)
    frame.pack()

    def open_estudiante():
        win.destroy()
        ventana_estudiante_menu()

    def open_admin():
        win.destroy()
        ventana_login_admin()

    tk.Button(frame, text="Estudiante", bg=BUTTON_COLOR, fg=BUTTON_FG, width=28, height=2, command=open_estudiante).pack(pady=12)
    tk.Button(frame, text="Bibliotecario (Administrador)", bg=BUTTON_COLOR, fg=BUTTON_FG, width=28, height=2, command=open_admin).pack(pady=12)
    tk.Button(win, text="Regresar (Bienvenida)", bg="#EEEEEE", width=18, command=lambda: (win.destroy(), ventana_bienvenida())).pack(pady=12)

# ----------------- Admin login -----------------
def ventana_login_admin():
    win = Toplevel(root)
    win.title("Bibliotecario - Login")
    win.geometry(f"{700}x{480}")
    win.configure(bg=BG)
    win.transient(root)

    tk.Label(win, text="Bibliotecario", font=("Helvetica", 28, "bold"), bg=BG).pack(pady=26)
    tk.Label(win, text="Introduce la contraseña del bibliotecario", bg=BG, fg=SUB_GREY).pack(pady=6)
    entrada = tk.Entry(win, show="*", justify="center", width=28)
    entrada.pack(pady=12)

    def validar():
        if entrada.get() == ADMIN_PASSWORD:
            messagebox.showinfo("Acceso", "Bienvenido bibliotecario.")
            registrar_log("Admin", "admin", "Inicio de sesión")
            win.destroy()
            ventana_admin_main()
        else:
            messagebox.showerror("Error", "Contraseña incorrecta.")
            registrar_log("Admin", "admin", "Intento fallido de inicio de sesión")

    tk.Button(win, text="Entrar", bg=BUTTON_COLOR, fg=BUTTON_FG, width=18, command=validar).pack(pady=10)
    tk.Button(win, text="Regresar", bg="#EEEEEE", width=14, command=lambda: (win.destroy(), ventana_roles())).pack(pady=8)

# ----------------- Estudiante menu -----------------
def ventana_estudiante_menu():
    win = Toplevel(root)
    win.title("Estudiante")
    win.geometry(f"{800}x{520}")
    win.configure(bg=BG)
    win.transient(root)

    tk.Label(win, text="Estudiante", font=("Helvetica", 28, "bold"), bg=BG).pack(pady=26)

    def registrar():
        win.destroy()
        ventana_registro_boleta()

    def iniciar():
        win.destroy()
        ventana_login_estudiante()

    tk.Button(win, text="Registrar cuenta", bg=BUTTON_COLOR, fg=BUTTON_FG, width=28, height=2, command=registrar).pack(pady=12)
    tk.Button(win, text="Iniciar sesión", bg=BUTTON_COLOR, fg=BUTTON_FG, width=28, height=2, command=iniciar).pack(pady=12)
    tk.Button(win, text="Regresar", bg="#EEEEEE", width=14, command=lambda: (win.destroy(), ventana_roles())).pack(pady=18)

# ----------------- Registro: Boleta -----------------
def ventana_registro_boleta():
    win = Toplevel(root)
    win.title("Registro - Boleta")
    win.geometry("600x420")
    win.configure(bg=BG)
    win.transient(root)

    tk.Label(win, text="Crear cuenta", font=("Helvetica", 24, "bold"), bg=BG).pack(pady=18)
    tk.Label(win, text="Introduce tu número de boleta", bg=BG, fg=SUB_GREY).pack(pady=6)

    entrada_boleta = tk.Entry(win, justify="center", width=28)
    entrada_boleta.pack(pady=10)

    def continuar():
        b = entrada_boleta.get().strip()
        if not b:
            messagebox.showerror("Error", "Ingresa tu número de boleta.")
            return
        if not validar_boleta(b):
            messagebox.showerror("Error", "Boleta inválida.")
            registrar_log("Estudiante", b, "Intento de registro con boleta inválida")
            return
        if b in USERS:
            messagebox.showinfo("Info", "Boleta ya registrada. Continúa para iniciar sesión.")
            registrar_log("Estudiante", b, "Intento de registro duplicado")
            win.destroy()
            ventana_login_estudiante(prefill_boleta=b)
            return
        win.destroy()
        ventana_crear_contrasena(b)

    tk.Button(win, text="Continuar", bg=BUTTON_COLOR, fg=BUTTON_FG, width=22, command=continuar).pack(pady=12)
    tk.Button(win, text="Regresar", bg="#EEEEEE", width=14, command=lambda: (win.destroy(), ventana_estudiante_menu())).pack(pady=6)

# ----------------- Crear contraseña -----------------
def ventana_crear_contrasena(boleta):
    win = Toplevel(root)
    win.title("Crear contraseña")
    win.geometry("600x420")
    win.configure(bg=BG)
    win.transient(root)

    tk.Label(win, text="Crear contraseña", font=("Helvetica", 24, "bold"), bg=BG).pack(pady=18)
    tk.Label(win, text=f"Boleta: {boleta}", bg=BG, fg=SUB_GREY).pack(pady=4)

    entrada_pw = tk.Entry(win, show="*", justify="center", width=28)
    entrada_pw.pack(pady=12)
    tk.Label(win, text="La contraseña debe tener al menos 7 caracteres,\nuna mayúscula y un número.", bg=BG, fg=SUB_GREY).pack(pady=6)

    def crear():
        pw = entrada_pw.get().strip()
        ok, msg = validar_contrasena(pw)
        if not ok:
            messagebox.showerror("Error", msg)
            return
        guardar_usuario_excel("Estudiante", boleta, pw)
        registrar_log("Estudiante", boleta, "Registro exitoso")
        messagebox.showinfo("Correcto", "Cuenta registrada. Ahora inicia sesión.")
        win.destroy()
        ventana_login_estudiante(prefill_boleta=boleta)

    tk.Button(win, text="Crear cuenta", bg=BUTTON_COLOR, fg=BUTTON_FG, width=18, command=crear).pack(pady=12)
    tk.Button(win, text="Regresar", bg="#EEEEEE", width=14, command=lambda: (win.destroy(), ventana_registro_boleta())).pack(pady=6)

# ----------------- Login estudiante -----------------
def ventana_login_estudiante(prefill_boleta=None):
    win = Toplevel(root)
    win.title("Iniciar sesión - Estudiante")
    win.geometry("700x480")
    win.configure(bg=BG)
    win.transient(root)

    tk.Label(win, text="Iniciar sesión", font=("Helvetica", 24, "bold"), bg=BG).pack(pady=18)
    tk.Label(win, text="Introduce tu boleta y contraseña", bg=BG, fg=SUB_GREY).pack(pady=6)

    e_boleta = tk.Entry(win, justify="center", width=28)
    e_boleta.pack(pady=8)
    e_pw = tk.Entry(win, show="*", justify="center", width=28)
    e_pw.pack(pady=8)
    if prefill_boleta:
        e_boleta.insert(0, prefill_boleta)

    def validar():
        b = e_boleta.get().strip()
        p = e_pw.get().strip()
        if not b or not p:
            messagebox.showerror("Error", "Completa boleta y contraseña.")
            return
        if b in USERS and USERS[b] == p:
            messagebox.showinfo("Bienvenido", "Inicio de sesión correcto.")
            CURRENT_USER["boleta"] = b
            registrar_log("Estudiante", b, "Inicio de sesión exitoso")
            win.destroy()
            ventana_principal_estudiante()
            return
        messagebox.showerror("Error", "Boleta o contraseña incorrectas.")
        registrar_log("Estudiante", b, "Intento fallido de inicio de sesión")

    tk.Button(win, text="Entrar", bg=BUTTON_COLOR, fg=BUTTON_FG, width=18, command=validar).pack(pady=10)
    tk.Button(win, text="Regresar", bg="#EEEEEE", width=14, command=lambda: (win.destroy(), ventana_estudiante_menu())).pack(pady=8)

# ----------------- Ventana principal estudiante -----------------
def ventana_principal_estudiante():
    win = Toplevel(root)
    win.title("CodeBook - Estudiante")
    win.geometry(f"{W}x{H}")
    win.configure(bg="white")
    win.transient(root)

    main_container = tk.Frame(win, bg="white")
    main_container.pack(fill="both", expand=True)
    sidebar = tk.Frame(main_container, width=SIDEBAR_W, bg=SIDEBAR_BG)
    sidebar.pack(side="left", fill="y")
    linea_div = tk.Frame(main_container, width=2, bg="#C0C0C0")
    linea_div.pack(side="left", fill="y")
    content = tk.Frame(main_container, bg="white")
    content.pack(side="left", fill="both", expand=True)

    logo = tk.Frame(sidebar, bg=SIDEBAR_BG)
    logo.pack(pady=14)
    tk.Label(logo, text="📘", font=("Arial", 20), bg=SIDEBAR_BG).pack(side="left")
    tk.Label(logo, text="CodeBook", font=("Helvetica", 14, "bold"), bg=SIDEBAR_BG).pack(side="left", padx=8)

    tk.Button(sidebar, text="Inicio", bg="#F5F3FB", width=24, anchor="w", relief="flat",
              command=lambda: render_catalog(content, win)).pack(pady=8, padx=10)
    tk.Button(sidebar, text="Buscar", bg=SIDEBAR_BG, width=24, anchor="w", relief="flat",
              command=lambda: render_buscar(content, win)).pack(pady=8, padx=10)
    tk.Button(sidebar, text="Apartados", bg=SIDEBAR_BG, width=24, anchor="w", relief="flat",
              command=lambda: render_apartados(content, win)).pack(pady=8, padx=10)
    tk.Button(sidebar, text="Reportes (ver respuesta)", bg=SIDEBAR_BG, width=24, anchor="w", relief="flat",
              command=lambda: render_reportes_alumno(content, win)).pack(pady=8, padx=10)
    
    def cerrar_sesion():
        registrar_log("Estudiante", CURRENT_USER["boleta"], "Cierre de sesión")
        CURRENT_USER["boleta"] = None
        win.destroy()
        ventana_estudiante_menu()
    
    tk.Button(sidebar, text="Cerrar sesión", bg="#EEEEEE", width=24, anchor="w", relief="flat",
              command=cerrar_sesion).pack(side="bottom", pady=18, padx=10)

    render_catalog(content, win)

# Render catálogo
def render_catalog(container, parent_win):
    for w in container.winfo_children():
        w.destroy()
    tk.Label(container, text="Catálogo de Libros", font=("Helvetica", 22, "bold"), bg="white").pack(pady=12, anchor="nw", padx=18)

    outer = tk.Frame(container, bg="white")
    outer.pack(fill="both", expand=True, padx=18, pady=8)
    canvas = tk.Canvas(outer, bg="white", highlightthickness=0)
    scrollbar = tk.Scrollbar(outer, orient="vertical", command=canvas.yview)
    frame = tk.Frame(canvas, bg="white")
    frame.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
    canvas.create_window((0,0), window=frame, anchor="nw")
    canvas.configure(yscrollcommand=scrollbar.set)
    canvas.pack(side="left", fill="both", expand=True)
    scrollbar.pack(side="right", fill="y")

    cols = 3
    gapx = 18
    gapy = 18
    for idx, libro in enumerate(BOOKS):
        r = idx // cols
        c = idx % cols
        card = tk.Frame(frame, bg="#F5EEFE", padx=10, pady=10)
        card.grid(row=r, column=c, padx=gapx, pady=gapy, sticky="n")
        thumb = load_thumb(libro.get("imagen_path",""), w=120, h=160)
        if thumb:
            lbl = tk.Label(card, image=thumb, bg="#F5EEFE")
            lbl.image = thumb
            lbl.pack()
        else:
            mini = tk.Canvas(card, width=120, height=160, bg="#F5EEFE", highlightthickness=0)
            mini.create_rectangle(8,10,112,150, fill="#C9A7F3", outline="")
            mini.create_text(60,80, text="Portada", fill="white")
            mini.pack()
        tk.Label(card, text=libro["titulo"], bg="#F5EEFE", font=("Helvetica", 12, "bold")).pack(pady=(8,2))
        tk.Label(card, text=libro["autor"], bg="#F5EEFE", fg=SUB_GREY).pack()
        status = f"Ejemplares: {libro['copies']}  •  {'Actualizado' if libro.get('actualizado',True) else 'No actualizado'}"
        tk.Label(card, text=status, bg="#F5EEFE", fg=SUB_GREY, font=("Helvetica",9)).pack(pady=(6,2))
        tk.Button(card, text="+ Ver", bg=BUTTON_COLOR, fg=BUTTON_FG, width=14,
                  command=lambda L=libro: abrir_ficha_libro(L, parent_win)).pack(pady=8)

# ----------------- Buscar -----------------
def render_buscar(container, parent_win):
    for w in container.winfo_children():
        w.destroy()
    
    tk.Label(container, text="Buscar libros", font=("Helvetica", 22, "bold"), bg="white").pack(pady=12, anchor="nw", padx=18)
    search_frame = tk.Frame(container, bg="white")
    search_frame.pack(padx=18, pady=8, anchor="nw", fill="x")
    search_border = tk.Frame(search_frame, bg="#E0E0E0", padx=2, pady=2)
    search_border.pack(fill="x")
    search_inner = tk.Frame(search_border, bg="white", padx=10, pady=8)
    search_inner.pack(fill="x")
    tk.Label(search_inner, text=" Buscar:", bg="white", font=("Helvetica", 10)).pack(side="left", padx=(0, 10))
    e = tk.Entry(search_inner, width=40, font=("Helvetica", 10))
    e.pack(side="left", fill="x", expand=True, padx=(0, 10))
    btn_buscar = tk.Button(search_inner, text="Buscar", bg=BUTTON_COLOR, fg=BUTTON_FG, 
                          font=("Helvetica", 10), command=lambda: do_search())
    btn_buscar.pack(side="left")
    tk.Frame(container, height=2, bg="#E0E0E0").pack(fill="x", padx=40, pady=15)
    filtros_frame = tk.Frame(container, bg="white")
    filtros_frame.pack(padx=18, pady=8, anchor="nw", fill="x")
    tk.Label(filtros_frame, text=" Filtros de búsqueda:", bg="white", 
            font=("Helvetica", 11, "bold")).pack(anchor="w", pady=(0, 8))
    filtros_border = tk.Frame(filtros_frame, bg="#E0E0E0", relief="solid", borderwidth=2)
    filtros_border.pack(fill="x", padx=2, pady=2)
    filtros_inner = tk.Frame(filtros_border, bg="white", padx=15, pady=12)
    filtros_inner.pack(fill="x")
    filtro_seleccionado = tk.StringVar(value="Todos")
    categorias = ["Todos", "Matemáticas", "Física", "Programación", "General"]
    tk.Label(filtros_inner, text="Categoría:", bg="white").pack(anchor="w", pady=(0, 8))
    radios_frame = tk.Frame(filtros_inner, bg="white")
    radios_frame.pack(anchor="w", fill="x")
    
    for i, cat in enumerate(categorias):
        rb = tk.Radiobutton(radios_frame, text=cat, variable=filtro_seleccionado, 
                           value=cat, bg="white", font=("Helvetica", 9))
        rb.pack(side="left", padx=8, pady=4)
    tk.Frame(container, height=2, bg="#E0E0E0").pack(fill="x", padx=40, pady=15)
    result_frame = tk.Frame(container, bg="white")
    result_frame.pack(fill="both", expand=True, padx=18, pady=8)
    
    def do_search():
        q = e.get().strip().lower()
        filtro = filtro_seleccionado.get()
        for w in result_frame.winfo_children():
            w.destroy()
        if not q:
            tk.Label(result_frame, text="Ingresa un término de búsqueda.", 
                    bg="white", fg=SUB_GREY).pack(pady=30)
            return
        matches = []
        for b in BOOKS:
            if q in b["titulo"].lower() or q in b["autor"].lower() or q in b["genero"].lower():
                if filtro == "Todos" or b["genero"] == filtro:
                    matches.append(b)
        if not matches:
            tk.Label(result_frame, text="No se encontraron libros.", 
                    bg="white", fg=SUB_GREY).pack(pady=30)
            return
        contador = tk.Label(result_frame, 
                           text=f" Se encontraron {len(matches)} libro(s)", 
                           bg="white", font=("Helvetica", 11, "bold"))
        contador.pack(anchor="w", pady=(0, 15))
        for lib in matches:
            card = tk.Frame(result_frame, bg="#F5EEFE", relief="solid", 
                           borderwidth=1, padx=15, pady=12)
            card.pack(fill="x", pady=8)
            info_frame = tk.Frame(card, bg="#F5EEFE")
            info_frame.pack(side="left", fill="both", expand=True)
            titulo_label = tk.Label(info_frame, text=lib["titulo"], 
                                   font=("Helvetica", 12, "bold"), bg="#F5EEFE")
            titulo_label.pack(anchor="w")
            tk.Label(info_frame, text=f"✍️ {lib['autor']} •  {lib['anio']}", 
                    bg="#F5EEFE", fg=SUB_GREY).pack(anchor="w", pady=2)
            cat_frame = tk.Frame(info_frame, bg="#F5EEFE")
            cat_frame.pack(anchor="w", pady=4)
            categoria_color = {
                "Matemáticas": "#E3F2FD", 
                "Física": "#F3E5F5", 
                "Programación": "#E8F5E8", 
                "General": "#FFF3E0"}
            color = categoria_color.get(lib["genero"], "#F5F5F5")
            cat_label = tk.Label(cat_frame, text=f" {lib['genero']}", 
                                bg=color, padx=8, pady=3, font=("Helvetica", 9))
            cat_label.pack(side="left", padx=5)
            disp_frame = tk.Frame(info_frame, bg="#F5EEFE")
            disp_frame.pack(anchor="w", pady=6)
            if lib['copies'] > 0:
                disp_text = f"Disponible ({lib['copies']} ejemplar(es))"
                disp_color = "green"
            else:
                disp_text = "No disponible"
                disp_color = "red"
            tk.Label(disp_frame, text=disp_text, bg="#F5EEFE", 
                    fg=disp_color, font=("Helvetica", 9)).pack(side="left")
            btn_frame = tk.Frame(card, bg="#F5EEFE")
            btn_frame.pack(side="right", padx=10)
            tk.Button(btn_frame, text="Ver detalles", bg=BUTTON_COLOR, fg=BUTTON_FG,
                     command=lambda L=lib: abrir_ficha_libro(L, parent_win)).pack()

# ----------------- Apartados -----------------
def render_apartados(container, parent_win):
    for w in container.winfo_children():
        w.destroy()
    tk.Label(container, text="Mis Apartados", font=("Helvetica", 22, "bold"), bg="white").pack(pady=12, anchor="nw", padx=18)
    frame = tk.Frame(container, bg="white")
    frame.pack(fill="both", expand=True, padx=18, pady=8)
    boleta = CURRENT_USER["boleta"]
    if not boleta:
        tk.Label(frame, text="Debes iniciar sesión para ver tus apartados.", bg="white").pack()
        return
    recientes = [a for a in APARTADOS if a["boleta"]==boleta]
    if not recientes:
        tk.Label(frame, text="No tienes apartados.", bg="white").pack()
        return
    tk.Label(frame, text="Mis apartados:", bg="white", font=("Helvetica",12,"bold")).pack(anchor="nw")
    for a in recientes:
        tk.Label(frame, text=f"- {a['titulo']} (confirmado: {a['fecha_confirmacion']})", bg="white").pack(anchor="w", pady=4)

def render_reportes_alumno(container, parent_win):
    for w in container.winfo_children():
        w.destroy()
    
    tk.Label(container, text="Reportes", font=("Helvetica", 22, "bold"), bg="white").pack(pady=12, anchor="nw", padx=18)
    
    btn_frame = tk.Frame(container, bg="white")
    btn_frame.pack(padx=18, pady=10, anchor="nw")
    
    tk.Button(btn_frame, text="Crear Nuevo Reporte", bg=BUTTON_COLOR, fg="white",
             font=("Helvetica", 11), command=lambda: abrir_formulario_reporte(parent_win)).pack()
    
    tk.Frame(container, height=2, bg="#E0E0E0").pack(fill="x", padx=40, pady=15)
    
    info_frame = tk.Frame(container, bg="white")
    info_frame.pack(fill="both", expand=True, padx=18, pady=10)
    
    tk.Label(info_frame, text="Envía reportes al bibliotecario sobre:", bg="white",
             font=("Helvetica", 12, "bold")).pack(anchor="w", pady=(0, 10))
    
    problemas = [
        "• Preguntas o dudas sobre libros",
        "• Errores en la información de libros", 
        "• Problemas al apartar libros",
        "• Fallas en el sistema",
        "• Sugerencias o comentarios"
    ]
    
    for prob in problemas:
        tk.Label(info_frame, text=prob, bg="white", fg=SUB_GREY).pack(anchor="w", pady=2)

def abrir_formulario_reporte(parent_win):
    top = Toplevel(root)
    top.title("Nuevo Reporte")
    top.geometry("520x600")  # Más alto para que quepa todo
    top.configure(bg="white")
    top.transient(parent_win)
    
    # Frame principal
    main_frame = tk.Frame(top, bg="white")
    main_frame.pack(fill="both", expand=True, padx=20, pady=15)
    
    tk.Label(main_frame, text="Nuevo Reporte", 
             font=("Helvetica", 16, "bold"), bg="white").pack(pady=10)
    
    # Verificar sesión
    boleta = CURRENT_USER["boleta"]
    if not boleta:
        tk.Label(main_frame, text="Debes iniciar sesión primero", 
                bg="white", fg="red").pack(pady=20)
        tk.Button(main_frame, text="Cerrar", command=top.destroy).pack(pady=10)
        return
    
    # Boleta
    tk.Label(main_frame, text=f"Boleta: {boleta}", 
            bg="white", font=("Helvetica", 11)).pack(pady=5)
    
    # Separador
    tk.Frame(main_frame, height=2, bg="#E0E0E0").pack(fill="x", pady=10)
    
    # Tipo de reporte
    tk.Label(main_frame, text="Tipo de Reporte:", 
            bg="white", font=("Helvetica", 11)).pack(anchor="w", pady=5)
    
    tipos = ["Preguntas o dudas", "Errores en libros", 
             "Problemas al apartar", "Bug o falla del programa", "Otro"]
    
    tipo_var = tk.StringVar(value=tipos[0])
    
    # Frame para opciones
    tipo_frame = tk.Frame(main_frame, bg="white")
    tipo_frame.pack(fill="x", pady=5)
    
    for i, tipo in enumerate(tipos):
        rb = tk.Radiobutton(tipo_frame, text=tipo, 
                           variable=tipo_var, value=tipo, 
                           bg="white", font=("Helvetica", 10))
        rb.grid(row=i, column=0, sticky="w", padx=10, pady=3)
    
    # Separador
    tk.Frame(main_frame, height=2, bg="#E0E0E0").pack(fill="x", pady=15)
    
    # Descripción
    tk.Label(main_frame, text="Descripcion:", 
            bg="white", font=("Helvetica", 11)).pack(anchor="w", pady=5)
    
    # Área de texto (más pequeña para que quepa)
    desc_frame = tk.Frame(main_frame, bg="#E0E0E0", padx=1, pady=1)
    desc_frame.pack(fill="x", pady=5)
    
    desc_text = tk.Text(desc_frame, height=5, wrap="word")  # Más pequeña: height=5
    desc_text.pack(padx=1, pady=1, fill="both", expand=True)
    
    # Botones (en la parte baja, siempre visibles)
    btn_frame = tk.Frame(main_frame, bg="white")
    btn_frame.pack(side="bottom", fill="x", pady=20)
    
    def enviar():
        tipo = tipo_var.get()
        desc = desc_text.get("1.0", "end").strip()
        
        if not desc:
            messagebox.showerror("Error", "Debes describir el problema.")
            return
        
        enviar_reporte_estudiante(boleta, tipo, desc)
        messagebox.showinfo("Exito", "Reporte enviado.")
        top.destroy()
    
    tk.Button(btn_frame, text="Enviar Reporte", 
             bg=BUTTON_COLOR, fg="white",
             font=("Helvetica", 11),
             command=enviar, width=15).pack(side="left", padx=10)
    
    tk.Button(btn_frame, text="Cancelar", 
             bg="#EEEEEE",
             command=top.destroy, width=10).pack(side="left", padx=10)

def abrir_ficha_libro(libro, caller_win):
    top = Toplevel(root)
    top.title(libro["titulo"])
    top.geometry("720x560")
    top.configure(bg="white")
    top.transient(caller_win)
    
    tk.Label(top, text=libro["titulo"], font=("Helvetica", 18, "bold"), bg="white", fg=TITLE_COLOR_BOOK).pack(pady=8)
    tk.Frame(top, height=2, bg="#DDDDDD").pack(fill="x", padx=40, pady=10)
    tk.Label(top, text=f"Autor: {libro['autor']}  •  Año: {libro['anio']}  •  Materia: {libro['genero']}", bg="white").pack(pady=4)
    if libro.get("imagen_path"):
        thumb = load_thumb(libro["imagen_path"], w=220, h=300)
        if thumb:
            lbl = tk.Label(top, image=thumb, bg="white")
            lbl.image = thumb
            lbl.pack(pady=8)
    tk.Label(top, text="Resumen:", bg="white").pack(anchor="w", padx=12)
    txt = tk.Text(top, height=6, wrap="word")
    txt.insert("1.0", libro.get("resumen","(sin resumen)"))
    txt.pack(padx=12, pady=6, fill="x")
    estado_text = "Disponible" if libro.get("disponible",True) else "No disponible"
    tk.Label(top, text=f"Ejemplares disponibles: {libro['copies']}  •  Estado: {estado_text}", bg="white", font=("Helvetica",12,"bold")).pack(pady=6)

    def apartar_action():
        if not CURRENT_USER["boleta"]:
            messagebox.showerror("Error", "Debes iniciar sesión como estudiante para apartar.")
            return
        if not libro.get("disponible", True):
            messagebox.showerror("No disponible", "No hay ejemplares disponibles.")
            return
        libro["resumen"] = txt.get("1.0","end").strip()
        confirm = messagebox.askyesno("Confirmar apartado", f"¿Deseas apartar '{libro['titulo']}'?\nCosto: $5 (no procesado).")
        if not confirm:
            return
        decrease_copy(libro)
        add_apartado(CURRENT_USER["boleta"], libro["titulo"])
        registrar_log("Estudiante", CURRENT_USER["boleta"], "Apartado de libro", f"Libro: {libro['titulo']}")
        mostrar_comprobante(libro, CURRENT_USER["boleta"])
        top.destroy()
    
    tk.Button(top, text="Apartar libro", bg=BUTTON_COLOR, fg=BUTTON_FG, width=18, command=apartar_action).pack(pady=6)
    tk.Button(top, text="Cerrar", command=top.destroy).pack(pady=6)

def mostrar_comprobante(lib, boleta):
    top = Toplevel(root)
    top.title("Comprobante de apartado")
    top.geometry("420x380")
    top.transient(root)
    tk.Label(top, text="Comprobante", font=("Helvetica",16,"bold")).pack(pady=8)
    tk.Label(top, text=f"Alumno (boleta): {boleta}").pack(pady=4)
    tk.Label(top, text=f"Libro: {lib['titulo']}").pack(pady=4)
    tk.Label(top, text=f"Fecha: {datetime.now().isoformat(timespec='seconds')}").pack(pady=4)
    tk.Label(top, text="Importe: $5.00 (no procesado)").pack(pady=6)
    tk.Label(top, text="Presenta este comprobante al bibliotecario para recoger tu libro.", fg=SUB_GREY, wraplength=380).pack(pady=8)
    tk.Button(top, text="Aceptar", command=top.destroy).pack(pady=10)

# ----------------- Admin -----------------
def ventana_admin_main():
    win = Toplevel(root)
    win.title("CodeBook - Bibliotecario")
    win.geometry(f"{W}x{H}")
    win.configure(bg="white")
    win.transient(root)

    main_container = tk.Frame(win, bg="white")
    main_container.pack(fill="both", expand=True)
    sidebar = tk.Frame(main_container, width=SIDEBAR_W, bg=SIDEBAR_BG)
    sidebar.pack(side="left", fill="y")
    linea_div = tk.Frame(main_container, width=2, bg="#C0C0C0")
    linea_div.pack(side="left", fill="y")
    content = tk.Frame(main_container, bg="white")
    content.pack(side="left", fill="both", expand=True)

    logo = tk.Frame(sidebar, bg=SIDEBAR_BG)
    logo.pack(pady=16)
    tk.Label(logo, text="📘", font=("Arial", 20), bg=SIDEBAR_BG).pack(side="left")
    tk.Label(logo, text="CodeBook", font=("Helvetica", 14, "bold"), bg=SIDEBAR_BG).pack(side="left", padx=8)

    def do_salir():
        registrar_log("Admin", "admin", "Cierre de sesión")
        win.destroy()
        ventana_roles()

    tk.Button(sidebar, text="Inicio", bg="#F5F3FB", width=24, anchor="w", relief="flat", command=lambda: render_admin_catalog(content, win)).pack(pady=8, padx=10)
    tk.Button(sidebar, text="Buscar", bg=SIDEBAR_BG, width=24, anchor="w", relief="flat", command=lambda: render_admin_buscar(content, win)).pack(pady=8, padx=10)
    tk.Button(sidebar, text="Reportes", bg=SIDEBAR_BG, width=24, anchor="w", relief="flat", command=lambda: render_admin_reportes(content, win)).pack(pady=8, padx=10)
    tk.Button(sidebar, text="Editar inventario", bg=SIDEBAR_BG, width=24, anchor="w", relief="flat", command=lambda: render_admin_inventario(content, win)).pack(pady=8, padx=10)
    tk.Button(sidebar, text="Cerrar sesión", bg="#EEEEEE", width=24, anchor="w", relief="flat", command=do_salir).pack(side="bottom", pady=18, padx=10)

    render_admin_catalog(content, win)

def render_admin_catalog(container, parent_win):
    for w in container.winfo_children():
        w.destroy()
    tk.Label(container, text="Catálogo (vista admin)", font=("Helvetica", 22, "bold"), bg="white").pack(pady=12, anchor="nw")
    outer = tk.Frame(container, bg="white")
    outer.pack(fill="both", expand=True, padx=18, pady=8)
    for idx, libro in enumerate(BOOKS):
        card = tk.Frame(outer, bg="#F5EEFE", padx=10, pady=10)
        card.grid(row=idx//3, column=idx%3, padx=18, pady=18)
        thumb = load_thumb(libro.get("imagen_path",""), w=120, h=160)
        if thumb:
            lbl = tk.Label(card, image=thumb, bg="#F5EEFE")
            lbl.image = thumb
            lbl.pack()
        else:
            mini = tk.Canvas(card, width=120, height=160, bg="#F5EEFE", highlightthickness=0)
            mini.create_rectangle(8,10,112,150, fill="#C9A7F3", outline="")
            mini.pack()
        tk.Label(card, text=libro["titulo"], bg="#F5EEFE", font=("Helvetica",12,"bold")).pack(pady=6)
        tk.Label(card, text=f"Ejemplares: {libro['copies']}", bg="#F5EEFE").pack()
        tk.Button(card, text="Editar Inventario", bg=BUTTON_COLOR, fg=BUTTON_FG, command=lambda L=libro: admin_editar_libro(L, parent_win)).pack(pady=6)

def render_admin_buscar(container, parent_win):
    for w in container.winfo_children():
        w.destroy()
    tk.Label(container, text="Buscar libros (admin)", font=("Helvetica",22,"bold"), bg="white").pack(pady=12, anchor="nw")
    frame = tk.Frame(container, bg="white")
    frame.pack(padx=18, pady=8)
    tk.Label(frame, text="Buscar:", bg="white").pack(side="left")
    e = tk.Entry(frame, width=36)
    e.pack(side="left", padx=8)
    result = tk.Frame(container, bg="white")
    result.pack(fill="both", expand=True, padx=18, pady=8)
    
    def do_search():
        q = e.get().strip().lower()
        for w in result.winfo_children():
            w.destroy()
        if not q:
            tk.Label(result, text="Ingresa criterio.", bg="white").pack()
            return
        found = [b for b in BOOKS if q in b["titulo"].lower() or q in b["autor"].lower() or q in b["genero"].lower()]
        for lib in found:
            row = tk.Frame(result, bg="#F5EEFE", padx=8, pady=8)
            row.pack(fill="x", pady=6)
            tk.Label(row, text=lib["titulo"], bg="#F5EEFE", font=("Helvetica",12,"bold")).pack(side="left", padx=8)
            tk.Button(row, text="Editar", bg=BUTTON_COLOR, fg=BUTTON_FG, command=lambda L=lib: admin_editar_libro(L, parent_win)).pack(side="right", padx=8)
    
    tk.Button(frame, text="Buscar", bg=BUTTON_COLOR, fg=BUTTON_FG, command=do_search).pack(side="left", padx=6)

def render_admin_reportes(container, parent_win):
    for w in container.winfo_children():
        w.destroy()
    tk.Label(container, text="Reportes (llenar respuestas)", font=("Helvetica",22,"bold"), bg="white").pack(pady=12, anchor="nw")
    alumnos = list({a["boleta"] for a in APARTADOS})
    if not alumnos:
        tk.Label(container, text="No hay apartados registrados.", bg="white").pack(pady=8)
        return
    tk.Label(container, text="Selecciona un alumno:", bg="white").pack(anchor="nw", padx=18)
    sel_var = tk.StringVar(value=alumnos[0])
    menu = tk.OptionMenu(container, sel_var, *alumnos)
    menu.pack(padx=18, pady=6, anchor="nw")
    details_frame = tk.Frame(container, bg="white")
    details_frame.pack(fill="x", padx=18, pady=8)
    
    def mostrar_info():
        for w in details_frame.winfo_children():
            w.destroy()
        boleta = sel_var.get()
        nombre = boleta
        titulos = [a["titulo"] for a in APARTADOS if a["boleta"]==boleta]
        tk.Label(details_frame, text=f"Boleta: {boleta}", bg="white").pack(anchor="w")
        tk.Label(details_frame, text=f"Titulos: {', '.join(titulos)}", bg="white").pack(anchor="w")
        tk.Label(details_frame, text="Fecha de préstamo:", bg="white").pack(anchor="w", pady=(8,0))
        e_prestamo = tk.Entry(details_frame, width=30)
        e_prestamo.pack(anchor="w")
        tk.Label(details_frame, text="Fecha de devolución:", bg="white").pack(anchor="w", pady=(8,0))
        e_devol = tk.Entry(details_frame, width=30)
        e_devol.pack(anchor="w")
        tk.Label(details_frame, text="Comentarios (opcional):", bg="white").pack(anchor="w", pady=(8,0))
        tx = tk.Text(details_frame, height=4, width=60)
        tx.pack(anchor="w")
        
        def guardar_rep():
            rep = {"boleta":boleta,"alumno_nombre":nombre,"titulos":titulos,
                   "fecha_prestamo":e_prestamo.get().strip(),"fecha_devolucion":e_devol.get().strip(),
                   "bibliotecario":"Bibliotecario","comentarios":tx.get("1.0","end").strip()}
            add_report(rep)
            registrar_log("Admin", "admin", "Creación de reporte", f"Para boleta: {boleta}")
            messagebox.showinfo("Guardado","Reporte guardado.")
        
        tk.Button(details_frame, text="Guardar reporte", bg=BUTTON_COLOR, fg=BUTTON_FG, command=guardar_rep).pack(pady=8)
    
    tk.Button(container, text="Cargar alumno", bg=BUTTON_COLOR, fg=BUTTON_FG, command=mostrar_info).pack(pady=6, padx=18, anchor="nw")

def render_admin_inventario(container, parent_win):
    for w in container.winfo_children():
        w.destroy()
    tk.Label(container, text="Editar inventario", font=("Helvetica",22,"bold"), bg="white").pack(pady=12, anchor="nw")
    form = tk.Frame(container, bg="white")
    form.pack(padx=18, pady=6, anchor="nw")
    tk.Label(form, text="Título:", bg="white").grid(row=0, column=0, sticky="w")
    e_t = tk.Entry(form, width=36)
    e_t.grid(row=0, column=1, pady=4)
    tk.Label(form, text="Autor:", bg="white").grid(row=1, column=0, sticky="w")
    e_a = tk.Entry(form, width=36)
    e_a.grid(row=1, column=1, pady=4)
    tk.Label(form, text="Año:", bg="white").grid(row=2, column=0, sticky="w")
    e_y = tk.Entry(form, width=20)
    e_y.grid(row=2, column=1, pady=4, sticky="w")
    tk.Label(form, text="Género:", bg="white").grid(row=3, column=0, sticky="w")
    e_g = tk.Entry(form, width=24)
    e_g.grid(row=3, column=1, pady=4, sticky="w")
    tk.Label(form, text="Ejemplares:", bg="white").grid(row=4, column=0, sticky="w")
    e_c = tk.Entry(form, width=8)
    e_c.grid(row=4, column=1, pady=4, sticky="w")
    tk.Label(form, text="Resumen:", bg="white").grid(row=5, column=0, sticky="nw")
    e_r = tk.Text(form, width=48, height=5)
    e_r.grid(row=5, column=1, pady=6)
    tk.Label(form, text="Portada (ruta):", bg="white").grid(row=6, column=0, sticky="w")
    img_var = tk.StringVar()
    e_img = tk.Entry(form, textvariable=img_var, width=36)
    e_img.grid(row=6, column=1, sticky="w")
    
    def browse():
        p = filedialog.askopenfilename(title="Seleccionar imagen", filetypes=[("Imagenes","*.png;*.jpg;*.jpeg;*.gif;*.bmp")])
        if p:
            img_var.set(p)
    
    tk.Button(form, text="Seleccionar imagen", command=browse).grid(row=6, column=2, padx=6)

    def agregar_nuevo():
        titulo = e_t.get().strip()
        autor = e_a.get().strip()
        anio = e_y.get().strip()
        genero = e_g.get().strip() or "General"
        resumen = e_r.get("1.0","end").strip()
        imagen = img_var.get().strip()
        copies = int(e_c.get().strip() or 1)
        add_book_mem(titulo, autor, anio, genero, resumen, imagen, copies, actualizado=True)
        registrar_log("Admin", "admin", "Agregar libro", f"Título: {titulo}")
        messagebox.showinfo("Agregado","Libro agregado en memoria.")
        e_t.delete(0,"end")
        e_a.delete(0,"end")
        e_y.delete(0,"end")
        e_g.delete(0,"end")
        e_r.delete("1.0","end")
        img_var.set("")
        e_c.delete(0,"end")
    
    tk.Button(form, text="Agregar libro", bg=BUTTON_COLOR, fg=BUTTON_FG, command=agregar_nuevo).grid(row=7, column=1, pady=8)

    tk.Label(container, text="Inventario actual:", bg="white", font=("Helvetica",12,"bold")).pack(pady=8, anchor="nw", padx=18)
    inv = tk.Frame(container, bg="white")
    inv.pack(fill="both", expand=True, padx=18, pady=6)
    headers = ["ID","Título","Autor","Año","Género","Ejemplares","Disponible","Acciones"]
    for j,h in enumerate(headers):
        tk.Label(inv, text=h, bg="white", font=("Helvetica",9,"bold")).grid(row=0,column=j,padx=6,pady=4)
    for i, bk in enumerate(BOOKS, start=1):
        tk.Label(inv, text=str(bk["id"]), bg="white").grid(row=i, column=0)
        tk.Label(inv, text=bk["titulo"], bg="white").grid(row=i, column=1, sticky="w")
        tk.Label(inv, text=bk["autor"], bg="white").grid(row=i, column=2, sticky="w")
        tk.Label(inv, text=bk["anio"], bg="white").grid(row=i, column=3)
        tk.Label(inv, text=bk["genero"], bg="white").grid(row=i, column=4)
        e_num = tk.Entry(inv, width=6)
        e_num.insert(0, str(bk["copies"]))
        e_num.grid(row=i, column=5)
        tk.Label(inv, text="SI" if bk["disponible"] else "NO", bg="white").grid(row=i, column=6)
        
        def make_edit(idx, entry):
            def save():
                try:
                    n = int(entry.get().strip())
                    BOOKS[idx]["copies"] = n
                    BOOKS[idx]["disponible"] = (n>0)
                    registrar_log("Admin", "admin", "Edición de inventario", f"Libro ID: {BOOKS[idx]['id']}, Nuevos ejemplares: {n}")
                    messagebox.showinfo("Guardado","Cambios guardados en memoria.")
                except:
                    messagebox.showerror("Error","Ejemplares debe ser número entero.")
            return save
        
        tk.Button(inv, text="Guardar", command=make_edit(i-1, e_num)).grid(row=i, column=7)

def admin_editar_libro(libro, parent_win):
    top = Toplevel(root)
    top.title(f"Editar - {libro['titulo']}")
    top.geometry("600x560")
    top.transient(parent_win)
    tk.Label(top, text=f"Editar libro: {libro['titulo']}", font=("Helvetica",14,"bold")).pack(pady=8)
    frm = tk.Frame(top)
    frm.pack(padx=12, pady=8, fill="x")
    tk.Label(frm, text="Título:").grid(row=0,column=0, sticky="w")
    et = tk.Entry(frm, width=40)
    et.grid(row=0,column=1)
    et.insert(0, libro["titulo"])
    tk.Label(frm, text="Autor:").grid(row=1,column=0, sticky="w")
    ea = tk.Entry(frm, width=40)
    ea.grid(row=1,column=1)
    ea.insert(0, libro["autor"])
    tk.Label(frm, text="Año:").grid(row=2,column=0, sticky="w")
    ey = tk.Entry(frm, width=12)
    ey.grid(row=2,column=1, sticky="w")
    ey.insert(0, libro["anio"])
    tk.Label(frm, text="Género:").grid(row=3,column=0, sticky="w")
    eg = tk.Entry(frm, width=24)
    eg.grid(row=3,column=1, sticky="w")
    eg.insert(0, libro["genero"])
    tk.Label(frm, text="Ejemplares:").grid(row=4,column=0, sticky="w")
    ec = tk.Entry(frm, width=8)
    ec.grid(row=4,column=1, sticky="w")
    ec.insert(0, str(libro["copies"]))
    tk.Label(frm, text="Resumen:").grid(row=5,column=0, sticky="nw")
    er = tk.Text(frm, width=48, height=6)
    er.grid(row=5,column=1, pady=6)
    er.insert("1.0", libro.get("resumen",""))
    tk.Label(frm, text="Portada (ruta):").grid(row=6,column=0, sticky="w")
    img_var = tk.StringVar(value=libro.get("imagen_path",""))
    eimg = tk.Entry(frm, textvariable=img_var, width=36)
    eimg.grid(row=6,column=1, sticky="w")
    
    def browse_img():
        p = filedialog.askopenfilename(title="Selecciona imagen", filetypes=[("Imagenes","*.png;*.jpg;*.jpeg;*.gif;*.bmp")])
        if p:
            img_var.set(p)
    
    tk.Button(frm, text="Seleccionar imagen", command=browse_img).grid(row=6,column=2,padx=6)
    var_actual = tk.IntVar(value=1 if libro.get("actualizado",True) else 0)
    tk.Checkbutton(frm, text="Actualizado", variable=var_actual).grid(row=7,column=1, sticky="w")

    def guardar():
        try:
            libro["titulo"] = et.get().strip()
            libro["autor"] = ea.get().strip()
            libro["anio"] = ey.get().strip()
            libro["genero"] = eg.get().strip()
            libro["copies"] = int(ec.get().strip())
            libro["resumen"] = er.get("1.0","end").strip()
            libro["imagen_path"] = img_var.get().strip()
            libro["actualizado"] = bool(var_actual.get())
            libro["disponible"] = libro["copies"] > 0
            registrar_log("Admin", "admin", "Edición de libro", f"Libro: {libro['titulo']}")
            messagebox.showinfo("Guardado","Cambios guardados en memoria.")
            top.destroy()
        except Exception as e:
            messagebox.showerror("Error","Revisa los campos. " + str(e))

    tk.Button(top, text="Guardar cambios", bg=BUTTON_COLOR, fg=BUTTON_FG, command=guardar).pack(pady=10)
    tk.Button(top, text="Cancelar", command=top.destroy).pack(pady=6)

# ----------------- INICIO -----------------
inicializar_app()
root.withdraw()
ventana_bienvenida()