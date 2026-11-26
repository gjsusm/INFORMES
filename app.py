"""
app.py — Punto de entrada principal.
Tema Corporativo Claro + Opciones de Inspección Avanzadas (Fuga Visible).
"""
import os
import sys
import json
import logging
import threading
import subprocess
import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext

RUTA_BASE = os.path.dirname(os.path.abspath(__file__))
os.chdir(RUTA_BASE)

LOG_DIR = RUTA_BASE
logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s",
                    handlers=[logging.FileHandler(os.path.join(LOG_DIR, "atipicidades.log"), encoding="utf-8")])
logger = logging.getLogger(__name__)

sys.path.insert(0, RUTA_BASE)

try:
    from core.logica_atipicidad import parse_periodo, calcular_asignacion, validar_periodos_sin_duplicados
    from core.autenticacion import verificar_credenciales, cambiar_password
    from data.base_datos import (
        buscar_historial_maestra, guardar_registro_informe, obtener_siguiente_numero_informe,
        validar_suministro, numero_informe_ya_existe, buscar_periodos_duplicados,
    )
    from docs.generador_word import generar_informe
except ImportError as e:
    messagebox.showerror("Error de Arquitectura", f"Falta un módulo del sistema:\n{e}")
    sys.exit()

try:
    with open(os.path.join(RUTA_BASE, "config.json"), "r", encoding="utf-8") as f:
        CONFIG = json.load(f)
except Exception as e:
    messagebox.showerror("Error Crítico", f"No se pudo cargar config.json:\n{e}")
    sys.exit()

APP_CFG = CONFIG.get("app", {})
MAX_MESES = APP_CFG.get("max_meses_evaluables", 6)
ASIG_CFG = CONFIG.get("asignaciones_m3", {})
USUARIO_ACTIVO = {"nombre": None, "usuario": None}

BG_APP, BG_PANEL, HEADER_BG = "#F4F6F9", "#FFFFFF", "#0A3D62"
TXT_MAIN, TXT_LABEL = "#2C3E50", "#576574"
BTN_PREV, BTN_GEN = "#2980B9", "#27AE60"
TXT_BTN = "#FFFFFF"
FUENTE_TITULO, FUENTE_LABEL, FUENTE_NORM, FUENTE_LOG = ("Segoe UI", 13, "bold"), ("Segoe UI", 10, "bold"), ("Segoe UI", 10), ("Consolas", 10)
COLOR_ERROR_BG = "#FDEDEC"
COLOR_ERROR_BORDE = "#C0392B"


def abrir_carpeta(ruta):
    """Abre la carpeta de resultados en el explorador de archivos del sistema.
    Antes solo funcionaba en Windows (os.startfile); en macOS/Linux no hacía
    nada, aunque el README lo anunciaba como multiplataforma."""
    try:
        if sys.platform == "win32":
            os.startfile(ruta)
        elif sys.platform == "darwin":
            subprocess.run(["open", ruta], check=False)
        else:
            subprocess.run(["xdg-open", ruta], check=False)
    except Exception as e:
        logger.warning(f"No se pudo abrir la carpeta automáticamente: {e}")


def mostrar_login():
    resultado = {"ok": False}
    win = tk.Tk()
    win.title("Acceso al Sistema")
    win.geometry("380x260")
    win.config(bg=BG_APP)
    win.resizable(False, False)
    
    win.update_idletasks()
    x = (win.winfo_screenwidth() - 380) // 2
    y = (win.winfo_screenheight() - 260) // 2
    win.geometry(f"+{x}+{y}")
    
    tk.Label(win, text="SISTEMA DE ATIPICIDADES", font=FUENTE_TITULO, bg=HEADER_BG, fg=TXT_BTN, pady=12).pack(fill=tk.X)
    frame = tk.Frame(win, bg=BG_PANEL, padx=30, pady=20, relief="solid", bd=1)
    frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=15)

    def entry_login(row, label, show=None):
        tk.Label(frame, text=label, font=FUENTE_LABEL, bg=BG_PANEL, fg=TXT_LABEL).grid(row=row, column=0, sticky="e", padx=8, pady=6)
        e = tk.Entry(frame, font=FUENTE_NORM, bg="#F8F9F9", fg=TXT_MAIN, relief="solid", bd=1, width=22, show=show or "")
        e.grid(row=row, column=1, pady=6, sticky="w")
        return e

    e_user = entry_login(0, "Usuario:")
    e_pass = entry_login(1, "Contraseña:", show="*")
    e_user.insert(0, "admin")
    
    lbl_msg = tk.Label(frame, text="", font=("Segoe UI", 9), bg=BG_PANEL, fg="#C0392B")
    lbl_msg.grid(row=2, column=0, columnspan=2, pady=4)

    def intentar_login(event=None):
        usuario = e_user.get().strip()
        password = e_pass.get()
        ok, nombre, msg = verificar_credenciales(usuario, password, RUTA_BASE)
        if ok:
            USUARIO_ACTIVO["nombre"] = nombre
            USUARIO_ACTIVO["usuario"] = usuario
            resultado["ok"] = True
            win.destroy()
        else:
            lbl_msg.config(text=msg)
            e_pass.delete(0, tk.END)

    e_pass.bind("<Return>", intentar_login)
    tk.Button(frame, text="Ingresar", font=FUENTE_LABEL, bg=BTN_PREV, fg=TXT_BTN, relief="flat", cursor="hand2", command=intentar_login, pady=6, width=18).grid(row=3, column=0, columnspan=2, pady=10)
    
    win.protocol("WM_DELETE_WINDOW", win.destroy)
    win.mainloop()
    return resultado["ok"]

def abrir_dialogo_cambiar_password(parent, ruta_base, usuario_actual):
    """Diálogo para cambiar la contraseña del usuario en sesión.
    Antes, cambiar_password() existía en core/autenticacion.py pero no había
    ninguna forma de llegar a ella desde la interfaz — ni siquiera para
    cumplir la propia recomendación del sistema de cambiar la contraseña
    por defecto tras el primer acceso."""
    win = tk.Toplevel(parent)
    win.title("Cambiar contraseña")
    win.geometry("360x260")
    win.config(bg=BG_APP)
    win.resizable(False, False)
    win.transient(parent)

    frame = tk.Frame(win, bg=BG_PANEL, padx=25, pady=20, relief="solid", bd=1)
    frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=15)

    def campo(row, label):
        tk.Label(frame, text=label, font=FUENTE_LABEL, bg=BG_PANEL, fg=TXT_LABEL).grid(row=row, column=0, sticky="e", padx=6, pady=6)
        e = tk.Entry(frame, font=FUENTE_NORM, bg="#F8F9F9", fg=TXT_MAIN, relief="solid", bd=1, width=18, show="*")
        e.grid(row=row, column=1, pady=6, sticky="w")
        return e

    e_actual = campo(0, "Actual:")
    e_nueva = campo(1, "Nueva:")
    e_confirmar = campo(2, "Confirmar:")

    lbl_msg = tk.Label(frame, text="", font=("Segoe UI", 9), bg=BG_PANEL, fg=COLOR_ERROR_BORDE, wraplength=280, justify="left")
    lbl_msg.grid(row=3, column=0, columnspan=2, pady=6)

    def confirmar(event=None):
        if e_nueva.get() != e_confirmar.get():
            lbl_msg.config(text="La nueva contraseña y su confirmación no coinciden.")
            return
        ok, msg = cambiar_password(usuario_actual, e_actual.get(), e_nueva.get(), ruta_base)
        if ok:
            messagebox.showinfo("Contraseña actualizada", msg, parent=win)
            win.destroy()
        else:
            lbl_msg.config(text=msg)

    e_confirmar.bind("<Return>", confirmar)
    tk.Button(frame, text="Guardar", font=FUENTE_LABEL, bg=BTN_GEN, fg=TXT_BTN, relief="flat",
              cursor="hand2", command=confirmar, pady=6, width=16).grid(row=4, column=0, columnspan=2, pady=10)

    # Centrar sobre la ventana principal y recién ahí capturar el foco: grab_set()
    # exige que la ventana ya esté dibujada (viewable), si no lanza TclError y
    # deja el diálogo a medio construir (en blanco).
    win.update_idletasks()
    x = parent.winfo_rootx() + (parent.winfo_width() // 2) - (win.winfo_width() // 2)
    y = parent.winfo_rooty() + (parent.winfo_height() // 2) - (win.winfo_height() // 2)
    win.geometry(f"+{max(x, 0)}+{max(y, 0)}")
    win.grab_set()

def crear_entry(parent, width=15):
    return tk.Entry(parent, width=width, font=FUENTE_NORM, bg="#F8F9F9", fg=TXT_MAIN, relief="solid", bd=1)

def get_val(entry, tipo=float):
    try: return tipo(entry.get().strip() or 0)
    except ValueError: return tipo(0)

def construir_ventana():
    ventana = tk.Tk()
    ventana.title("Gestión Comercial | EPS Atipicidades")
    ventana.geometry("820x900")
    ventana.config(bg=BG_APP)
    style = ttk.Style()
    style.theme_use('clam')
    
    cab = tk.Frame(ventana, bg=HEADER_BG, pady=12)
    cab.pack(fill=tk.X)
    tk.Label(cab, text="SISTEMA DE FACTURACIÓN Y ATIPICIDADES", font=FUENTE_TITULO, bg=HEADER_BG, fg="#FFFFFF").pack()
    fila_usuario = tk.Frame(cab, bg=HEADER_BG)
    fila_usuario.pack()
    tk.Label(fila_usuario, text=f"👤 Usuario: {USUARIO_ACTIVO.get('nombre', 'Admin')}", font=("Segoe UI", 9), bg=HEADER_BG, fg="#1ABC9C").pack(side=tk.LEFT)
    lbl_cambiar_pass = tk.Label(fila_usuario, text="   🔒 Cambiar contraseña", font=("Segoe UI", 9, "underline"), bg=HEADER_BG, fg="#F4F6F9", cursor="hand2")
    lbl_cambiar_pass.pack(side=tk.LEFT)
    lbl_cambiar_pass.bind("<Button-1>", lambda e: abrir_dialogo_cambiar_password(ventana, RUTA_BASE, USUARIO_ACTIVO.get("usuario", "admin")))

    canvas = tk.Canvas(ventana, bg=BG_APP, highlightthickness=0)
    scrollbar = ttk.Scrollbar(ventana, orient="vertical", command=canvas.yview)
    canvas.configure(yscrollcommand=scrollbar.set)
    scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
    canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    
    frame_scroll = tk.Frame(canvas, bg=BG_APP)
    canvas.create_window((0, 0), window=frame_scroll, anchor="nw")
    frame_scroll.bind("<Configure>", lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
    canvas.bind("<Configure>", lambda e: canvas.itemconfig(canvas.find_withtag("all")[0], width=e.width))
    ventana.bind_all("<MouseWheel>", lambda e: canvas.yview_scroll(int(-1*(e.delta/120)), "units"))

    frame_form = tk.Frame(frame_scroll, bg=BG_PANEL, pady=15, padx=20, relief="solid", bd=1)
    frame_form.pack(pady=12, padx=15, fill=tk.X)

    tk.Label(frame_form, text="N° Informe:", bg=BG_PANEL, fg=TXT_LABEL, font=FUENTE_LABEL).grid(row=0, column=0, sticky="e", padx=10, pady=6)
    e_inf = crear_entry(frame_form, 12)
    e_inf.grid(row=0, column=1, sticky="w")
    e_inf.insert(0, obtener_siguiente_numero_informe(RUTA_BASE))
    
    tk.Label(frame_form, text="Suministro:", bg=BG_PANEL, fg=TXT_LABEL, font=FUENTE_LABEL).grid(row=1, column=0, sticky="e", padx=10, pady=6)
    e_sum = crear_entry(frame_form, 15)
    e_sum.grid(row=1, column=1, sticky="w")
    
    tk.Label(frame_form, text="Ref. Memo:", bg=BG_PANEL, fg=TXT_LABEL, font=FUENTE_LABEL).grid(row=1, column=2, sticky="e", padx=10, pady=6)
    e_mem = crear_entry(frame_form, 15)
    e_mem.grid(row=1, column=3, sticky="w")
    
    tk.Label(frame_form, text="Meses a evaluar:", bg=BG_PANEL, fg=TXT_MAIN, font=FUENTE_LABEL).grid(row=2, column=0, sticky="e", padx=10, pady=15)
    combo_meses = ttk.Combobox(frame_form, values=[str(i) for i in range(1, MAX_MESES + 1)], width=5, state="readonly")
    combo_meses.current(0)
    combo_meses.grid(row=2, column=1, sticky="w")

    frame_meses = tk.Frame(frame_form, bg=BG_PANEL)
    frame_meses.grid(row=3, column=0, columnspan=4, pady=4, sticky="ew")
    filas_meses = []

    for i in range(MAX_MESES):
        lf = tk.LabelFrame(frame_meses, text=f" Mes {i + 1} ", bg=BG_PANEL, fg=HEADER_BG, font=FUENTE_LABEL, padx=10, pady=8, bd=1)
        tk.Label(lf, text="Periodo:", bg=BG_PANEL, fg=TXT_LABEL, font=FUENTE_LABEL).grid(row=0, column=0)
        ep = crear_entry(lf, 12)
        ep.grid(row=0, column=1, padx=5)
        tk.Label(lf, text="Consumo(m³):", bg=BG_PANEL, fg=TXT_LABEL, font=FUENTE_LABEL).grid(row=0, column=2)
        ec = crear_entry(lf, 6)
        ec.grid(row=0, column=3, padx=5)
        tk.Label(lf, text="Promedio(m³):", bg=BG_PANEL, fg=TXT_LABEL, font=FUENTE_LABEL).grid(row=0, column=4)
        epr = crear_entry(lf, 6)
        epr.grid(row=0, column=5, padx=5)
        
        tk.Label(lf, text="Inspección:", bg=BG_PANEL, fg="#D35400", font=FUENTE_LABEL).grid(row=1, column=0, pady=8, sticky="e")
        
        # Opciones de inspección según el Art. 92.3 y 92.4 del TUO del Reglamento
        # de Calidad. Se agregaron las dos variantes de "Fuga NO Visible": la
        # norma da 15 días para reparar y exige una reverificación; el usuario
        # elige aquí el resultado ya conocido de esa reverificación.
        opciones_inspeccion = [
            "Sí se realizó (Se adjunta Acta)",
            "Sí se realizó (Fuga Visible - Rechazo)",
            "Sí se realizó (Fuga NO Visible - Reparada dentro del plazo)",
            "Sí se realizó (Fuga NO Visible - Persiste tras el plazo)",
            "No se realizó (Predio Cerrado)",
            "No se realizó (Omisión EPS)",
        ]
        cinsp = ttk.Combobox(lf, values=opciones_inspeccion, state="readonly", width=45)
        cinsp.current(0)
        cinsp.grid(row=1, column=1, columnspan=3, pady=8, sticky="w")
        filas_meses.append((lf, ep, ec, epr, cinsp))

    filas_meses[0][0].pack(pady=4, fill=tk.X)
    combo_meses.bind("<<ComboboxSelected>>", lambda e: [lf.pack(pady=4, fill=tk.X) if i < int(combo_meses.get()) else lf.pack_forget() for i, (lf, *_) in enumerate(filas_meses)])

    f_uni = tk.LabelFrame(frame_form, text=" Unidades de Uso ", bg=BG_PANEL, fg=HEADER_BG, font=FUENTE_LABEL, pady=8, padx=10, bd=1)
    f_uni.grid(row=4, column=0, columnspan=4, pady=12)
    entries_uni = {}
    for i, (cat, cfg) in enumerate(ASIG_CFG.items()):
        tk.Label(f_uni, text=f"{cfg['abrev']}:", bg=BG_PANEL, fg=TXT_LABEL, font=FUENTE_LABEL).grid(row=0, column=i*2, padx=4)
        e = crear_entry(f_uni, 4)
        e.insert(0, "1" if i==0 else "0")
        e.grid(row=0, column=i*2+1, padx=4)
        entries_uni[cat] = e

    f_foot = tk.Frame(frame_scroll, bg=BG_APP)
    f_foot.pack(fill=tk.X, padx=15, pady=5)
    
    btn_prev = tk.Button(f_foot, text="1. PREVISUALIZAR DATOS", font=("Segoe UI", 11, "bold"), bg=BTN_PREV, fg=TXT_BTN, relief="flat", cursor="hand2", pady=8)
    btn_prev.pack(fill=tk.X, pady=(0, 5))
    
    btn_gen = tk.Button(f_foot, text="2. GENERAR INFORME WORD Y GUARDAR", font=("Segoe UI", 11, "bold"), bg=BTN_GEN, fg=TXT_BTN, relief="flat", cursor="hand2", pady=8, state=tk.DISABLED)
    btn_gen.pack(fill=tk.X)

    f_prev = tk.LabelFrame(frame_scroll, text=" Consola de Dictamen (IA Comercial) ", bg=BG_PANEL, fg=HEADER_BG, font=FUENTE_LABEL, pady=8, padx=10, bd=1)
    f_prev.pack(pady=6, padx=15, fill=tk.X)
    t_prev = scrolledtext.ScrolledText(f_prev, width=80, height=8, font=FUENTE_LOG, bg="#F0F3F4", fg="#2C3E50", relief="solid", bd=1)
    t_prev.pack(fill=tk.X)

    datos_temporales = {}

    # --- Validación en línea: los campos con error se marcan en rojo en vez de
    # que el usuario tenga que adivinar cuál falló leyendo solo la consola. ---
    def marcar_error(entry):
        entry.config(bg=COLOR_ERROR_BG, highlightbackground=COLOR_ERROR_BORDE, highlightcolor=COLOR_ERROR_BORDE, highlightthickness=1)

    def limpiar_marca(entry):
        entry.config(bg="#F8F9F9", highlightthickness=0)

    def limpiar_marcas():
        limpiar_marca(e_inf)
        limpiar_marca(e_sum)
        for e in entries_uni.values():
            limpiar_marca(e)
        for _, ep, *_ in filas_meses:
            limpiar_marca(ep)

    def accionar_previsualizar():
        t_prev.delete(1.0, tk.END)
        limpiar_marcas()
        try:
            p_inf, p_sum, p_mem = e_inf.get().strip(), e_sum.get().strip(), e_mem.get().strip()
            ok, _, msg = validar_suministro(p_sum)
            if not ok:
                marcar_error(e_sum)
                raise ValueError(msg)

            cants = {c: get_val(e, int) for c, e in entries_uni.items()}
            tot_uni, asig_tot, lim_asig, det_asig = calcular_asignacion(cants, ASIG_CFG)
            if tot_uni == 0:
                for e in entries_uni.values():
                    marcar_error(e)
                raise ValueError("Ingresa al menos 1 unidad.")

            periodos = []
            periodos_crudos = []
            for i in range(int(combo_meses.get())):
                _, ep, ec, epr, cinsp = filas_meses[i]
                m, y, txt = parse_periodo(ep.get())
                if m == 0:
                    marcar_error(ep)
                    raise ValueError(f"Mes {i + 1} no válido (Ej: Enero 2026).")
                periodos.append({"m": m, "y": y, "txt": txt, "c": get_val(ec), "p": get_val(epr), "insp": cinsp.get()})
                periodos_crudos.append((m, y, txt))

            ok_dup, msg_dup = validar_periodos_sin_duplicados(periodos_crudos)
            if not ok_dup:
                raise ValueError(msg_dup)

            periodos.sort(key=lambda x: (x["y"], x["m"]))

            # La lectura de la Base Maestra (y del registro de auditoría) puede
            # tardar si el archivo es grande; se hace en un hilo aparte para
            # que la ventana no se congele mientras tanto.
            btn_prev.config(state=tk.DISABLED, text="Consultando...")
            ventana.update_idletasks()

            def trabajo():
                hist_bd, msg_bd = buscar_historial_maestra(p_sum, RUTA_BASE, "BASE_MAESTRA_ATIPICOS.xlsx")
                periodos_txt = [p["txt"] for p in periodos]
                repetidos = buscar_periodos_duplicados(RUTA_BASE, p_sum, periodos_txt, "Registro_Informes_Generados.xlsx")
                ventana.after(0, lambda: _al_terminar_previsualizar(hist_bd, msg_bd, repetidos))

            def _al_terminar_previsualizar(hist_bd, msg_bd, repetidos):
                datos_temporales["params"] = {
                    "config": CONFIG, "n_informe": p_inf, "suministro": p_sum, "memo": p_mem,
                    "num_meses": len(periodos), "total_unidades": tot_uni, "asig_total": asig_tot,
                    "limite_asig": lim_asig, "detalles_asig": det_asig, "historial_bd": hist_bd,
                    "periodos": periodos, "ruta_base": RUTA_BASE, "usuario_actual": USUARIO_ACTIVO.get("nombre", "Admin")
                }
                datos_temporales["periodos_repetidos"] = repetidos

                aviso_dup = ""
                if repetidos:
                    marcar_error(e_sum)
                    aviso_dup = (f"\n\n⚠️ ATENCIÓN: ya existe un informe registrado para este suministro "
                                 f"en: {', '.join(repetidos)}. Verifica que no sea un reproceso accidental.")

                t_prev.insert(tk.END, f"✅ PREVISUALIZACIÓN COMPLETADA\n- Suministro: {p_sum}\n- Estado BD: {msg_bd}\n- Límite Atípico: {lim_asig} m3{aviso_dup}\n\nPresiona 'GENERAR INFORME' para compilar el Word.")
                btn_prev.config(state=tk.NORMAL, text="1. PREVISUALIZAR DATOS")
                btn_gen.config(state=tk.NORMAL)

            threading.Thread(target=trabajo, daemon=True).start()

        except Exception as e:
            t_prev.insert(tk.END, f"❌ ERROR: {str(e)}")
            btn_gen.config(state=tk.DISABLED)

    def accionar_generar():
        p_inf = datos_temporales["params"]["n_informe"]
        if numero_informe_ya_existe(RUTA_BASE, p_inf, "Registro_Informes_Generados.xlsx"):
            marcar_error(e_inf)
            sugerido = obtener_siguiente_numero_informe(RUTA_BASE)
            messagebox.showerror(
                "N° de informe repetido",
                f"El N° de informe '{p_inf}' ya existe en el registro de auditoría.\n"
                f"Corrígelo antes de generar (sugerido: {sugerido})."
            )
            return

        repetidos = datos_temporales.get("periodos_repetidos") or []
        if repetidos:
            continuar = messagebox.askyesno(
                "Posible informe duplicado",
                f"Ya existe un informe registrado para este suministro en: {', '.join(repetidos)}.\n\n"
                f"¿Seguro que deseas generar otro informe para el/los mismo(s) periodo(s)?"
            )
            if not continuar:
                return

        btn_prev.config(state=tk.DISABLED)
        btn_gen.config(state=tk.DISABLED, text="Procesando...")
        ventana.update_idletasks()

        def _al_terminar_generar(ok, ruta_doc=None, res=None, msg_g=None, error=None):
            if ok:
                t_prev.delete(1.0, tk.END)
                t_prev.insert(tk.END, f"✅ ÉXITO: Documento generado en:\n{ruta_doc}\n\n[RESUMEN DEL CASO]\n{res}\n\n[SISTEMA DB]\n{msg_g}")
                e_inf.delete(0, tk.END)
                e_inf.insert(0, obtener_siguiente_numero_informe(RUTA_BASE))
                abrir_carpeta(RUTA_BASE)
            else:
                t_prev.insert(tk.END, f"\n❌ ERROR AL GENERAR: {error}")
                btn_gen.config(state=tk.NORMAL)
            btn_gen.config(text="2. GENERAR INFORME WORD Y GUARDAR")
            btn_prev.config(state=tk.NORMAL)

        def trabajo():
            try:
                ruta_doc, log_bd, res, _ = generar_informe(datos_temporales["params"])
                msg_g = guardar_registro_informe(log_bd, RUTA_BASE, "Registro_Informes_Generados.xlsx")
                ventana.after(0, lambda: _al_terminar_generar(True, ruta_doc=ruta_doc, res=res, msg_g=msg_g))
            except Exception as e:
                err_msg = str(e)
                ventana.after(0, lambda: _al_terminar_generar(False, error=err_msg))
                
        threading.Thread(target=trabajo, daemon=True).start()

    btn_prev.config(command=accionar_previsualizar)
    btn_gen.config(command=accionar_generar)
    return ventana

if __name__ == "__main__":
    if mostrar_login():
        app = construir_ventana()
        app.mainloop()
    else:
        sys.exit(0)