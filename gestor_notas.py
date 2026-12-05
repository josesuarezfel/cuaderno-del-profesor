import ctypes
from datetime import datetime
import json
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import unicodedata
import urllib.error
import urllib.request
import webbrowser
import tkinter as tk
from tkinter import filedialog
import customtkinter as ctk
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# ---------------------------------------------------------------------------
# Configuración global, versión y rutas
# ---------------------------------------------------------------------------
APP_VERSION = "1.2.2"
GITHUB_REPO = "josesuarezfel/cuaderno-del-profesor"
GITHUB_API_LATEST = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"
MAX_BACKUPS = 5
MAX_UNDO_STEPS = 30

ctk.set_appearance_mode("Light")
ctk.set_default_color_theme("blue")

if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
    RESOURCE_DIR = getattr(sys, "_MEIPASS", BASE_DIR)
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
    RESOURCE_DIR = BASE_DIR

CARPETA_DATOS = os.path.join(BASE_DIR, "Asignaturas_Excel")

# ---------------------------------------------------------------------------
# Sistema de diseño moderno (Windows 11 / Fluent)
# Tuplas (Modo Claro, Modo Oscuro)
# ---------------------------------------------------------------------------
PALETTE = {
    # Superficies
    "canvas": ("#F3F5F8", "#0F172A"),
    "card": ("#FFFFFF", "#1E293B"),
    "subtle": ("#F8FAFC", "#162033"),
    "header_table": ("#F1F5F9", "#243247"),
    "row_alt": ("#F8FAFC", "#172235"),
    "border": ("#E2E8F0", "#2E3C54"),
    "border_strong": ("#CBD5E1", "#3B4D6B"),
    "divider": ("#EDF2F7", "#27354C"),
    # Tipografía
    "text": ("#0F172A", "#F8FAFC"),
    "text_secondary": ("#475569", "#CBD5E1"),
    "text_muted": ("#64748B", "#94A3B8"),
    # Azul institucional (acción principal y foco)
    "primary": ("#1D4ED8", "#2563EB"),
    "primary_hover": ("#1E40AF", "#1D4ED8"),
    "primary_soft": ("#EFF6FF", "#172554"),
    "primary_text": ("#1D4ED8", "#93C5FD"),
    "primary_border": ("#BFDBFE", "#1E3A8A"),
    # Botones secundarios neutros
    "btn_sec_bg": ("#FFFFFF", "#1E293B"),
    "btn_sec_hover": ("#F1F5F9", "#283548"),
    "btn_sec_border": ("#CBD5E1", "#3B4D6B"),
    "btn_sec_text": ("#1E293B", "#F1F5F9"),
    # Inputs
    "input_bg": ("#FFFFFF", "#0F172A"),
    "input_border": ("#CBD5E1", "#334155"),
    "input_focus": ("#1D4ED8", "#3B82F6"),
    # Semánticos suaves (solo para datos)
    "success_bg": ("#ECFDF5", "#064E3B"),
    "success_text": ("#047857", "#6EE7B7"),
    "success_bar": ("#10B981", "#34D399"),
    "danger_bg": ("#FEF2F2", "#450A0A"),
    "danger_text": ("#B91C1C", "#FCA5A5"),
    "danger_hover": ("#FEE2E2", "#7F1D1D"),
    "danger_btn": ("#DC2626", "#DC2626"),
    "danger_btn_hover": ("#B91C1C", "#B91C1C"),
    "warning_bg": ("#FFFBEB", "#451A03"),
    "warning_text": ("#B45309", "#FCD34D"),
    "warning_bar": ("#F59E0B", "#FBBF24"),
    # Chips neutros
    "chip_bg": ("#E2E8F0", "#334155"),
    "chip_text": ("#334155", "#E2E8F0"),
    # Scrollbars discretos
    "scroll_track": ("#F1F5F9", "#162033"),
    "scroll_thumb": ("#CBD5E1", "#3B4D6B"),
    "scroll_hover": ("#94A3B8", "#64748B"),
    # Barra de progreso
    "progress_track": ("#E2E8F0", "#334155"),
}

FONT_FAMILY = "Segoe UI"


def font(size=13, weight="normal"):
    return (FONT_FAMILY, size, weight) if weight != "normal" else (FONT_FAMILY, size)


def ruta_recurso(nombre_archivo):
    candidatos = [
        os.path.join(RESOURCE_DIR, nombre_archivo),
        os.path.join(BASE_DIR, nombre_archivo),
    ]
    for ruta in candidatos:
        if os.path.exists(ruta):
            return ruta
    return None


def aplicar_icono_ventana(ventana):
    ruta_ico = ruta_recurso("icono.ico")
    if not ruta_ico:
        return

    def _set_ico():
        try:
            if ventana.winfo_exists():
                ventana.iconbitmap(ruta_ico)
        except Exception:
            pass

    _set_ico()
    # CustomTkinter sobreescribe el icono de CTkToplevel a los ~200 ms
    try:
        ventana.after(260, _set_ico)
    except Exception:
        pass


def sincronizar_barra_titulo_windows(ventana, oscuro):
    if os.name != "nt":
        return
    try:
        ventana.update_idletasks()
        hwnd = ctypes.windll.user32.GetParent(ventana.winfo_id())
        valor = ctypes.c_int(1 if oscuro else 0)
        for attr in (20, 19):
            ctypes.windll.dwmapi.DwmSetWindowAttribute(
                hwnd, attr, ctypes.byref(valor), ctypes.sizeof(valor)
            )
    except Exception:
        pass


def normalizar_texto(texto):
    nfd = unicodedata.normalize("NFD", str(texto).lower())
    return "".join(c for c in nfd if unicodedata.category(c) != "Mn")


def formatear_numero(valor, decimales=2):
    if abs(valor - round(valor)) < 1e-9:
        return str(int(round(valor)))
    s = f"{valor:.{decimales}f}".rstrip("0").rstrip(".")
    return s


def color_actual(clave):
    par = PALETTE[clave]
    if isinstance(par, tuple):
        return par[1] if ctk.get_appearance_mode().lower() == "dark" else par[0]
    return par


# ---------------------------------------------------------------------------
# Componentes reutilizables
# ---------------------------------------------------------------------------
class AutoScrollTableFrame(ctk.CTkFrame):
    """Contenedor de tabla con scroll vertical y horizontal automáticos (ocultos si cabe)."""

    def __init__(self, master, **kwargs):
        super().__init__(master, fg_color=PALETTE["card"], corner_radius=0, **kwargs)
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)

        self.canvas = tk.Canvas(
            self,
            highlightthickness=0,
            bd=0,
            bg=color_actual("card"),
        )
        self.canvas.grid(row=0, column=0, sticky="nsew")

        self.v_scroll = ctk.CTkScrollbar(
            self,
            orientation="vertical",
            command=self.canvas.yview,
            fg_color="transparent",
            button_color=PALETTE["scroll_thumb"],
            button_hover_color=PALETTE["scroll_hover"],
            width=12,
        )
        self.h_scroll = ctk.CTkScrollbar(
            self,
            orientation="horizontal",
            command=self.canvas.xview,
            fg_color="transparent",
            button_color=PALETTE["scroll_thumb"],
            button_hover_color=PALETTE["scroll_hover"],
            height=12,
        )

        self.canvas.configure(
            yscrollcommand=self.v_scroll.set,
            xscrollcommand=self.h_scroll.set,
        )

        self.inner = ctk.CTkFrame(self.canvas, fg_color=PALETTE["card"], corner_radius=0)
        self._win_id = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")

        self._v_visible = False
        self._h_visible = False
        self._refresh_job = None

        self.inner.bind("<Configure>", self._programar_actualizacion)
        self.canvas.bind("<Configure>", self._programar_actualizacion)

        self._vincular_rueda()

    def _vincular_rueda(self):
        def _on_mousewheel(event):
            widget = self.winfo_containing(event.x_root, event.y_root)
            if not self._es_descendiente(widget):
                return
            delta = -1 * int(event.delta / 120) if event.delta else 0
            if delta == 0:
                return
            if event.state & 0x0001:  # Shift -> horizontal
                if self._h_visible:
                    self.canvas.xview_scroll(delta, "units")
            else:
                if self._v_visible:
                    self.canvas.yview_scroll(delta, "units")

        self.winfo_toplevel().bind("<MouseWheel>", _on_mousewheel, add="+")

    def _es_descendiente(self, widget):
        actual = widget
        while actual is not None:
            if actual == self or actual == self.canvas or actual == self.inner:
                return True
            actual = getattr(actual, "master", None)
        return False

    def _programar_actualizacion(self, _event=None):
        if self._refresh_job is not None:
            try:
                self.after_cancel(self._refresh_job)
            except Exception:
                pass
        self._refresh_job = self.after(15, self.actualizar_scroll)

    def actualizar_scroll(self):
        self._refresh_job = None
        if not self.winfo_exists():
            return
        self.update_idletasks()
        can_w = max(self.canvas.winfo_width(), 1)
        can_h = max(self.canvas.winfo_height(), 1)
        req_w = self.inner.winfo_reqwidth()
        req_h = self.inner.winfo_reqheight()

        necesita_h = req_w > can_w + 2
        necesita_v = req_h > can_h + 2

        target_w = req_w if necesita_h else can_w
        self.canvas.itemconfigure(self._win_id, width=target_w)

        if necesita_v != self._v_visible:
            self._v_visible = necesita_v
            if necesita_v:
                self.v_scroll.grid(row=0, column=1, sticky="ns", padx=(2, 4), pady=4)
            else:
                self.v_scroll.grid_remove()
                self.canvas.yview_moveto(0.0)

        if necesita_h != self._h_visible:
            self._h_visible = necesita_h
            if necesita_h:
                self.h_scroll.grid(row=1, column=0, sticky="ew", padx=4, pady=(2, 4))
            else:
                self.h_scroll.grid_remove()
                self.canvas.xview_moveto(0.0)

        self.canvas.configure(scrollregion=(0, 0, max(target_w, can_w), max(req_h, can_h)))

    def actualizar_tema(self):
        self.canvas.configure(bg=color_actual("card"))

    def reiniciar_posicion(self):
        self.canvas.yview_moveto(0.0)
        self.canvas.xview_moveto(0.0)

    def asegurar_visible(self, widget):
        try:
            self.update_idletasks()
            inner_y = self.inner.winfo_rooty()
            w_top = widget.winfo_rooty() - inner_y
            w_bot = w_top + widget.winfo_height()
            total_h = max(self.inner.winfo_reqheight(), 1)
            can_h = self.canvas.winfo_height()
            if total_h <= can_h:
                return
            view_top = self.canvas.yview()[0] * total_h
            view_bot = view_top + can_h
            margen = 28
            if w_top - margen < view_top:
                self.canvas.yview_moveto(max(0.0, (w_top - margen) / total_h))
            elif w_bot + margen > view_bot:
                self.canvas.yview_moveto(min(1.0, (w_bot + margen - can_h) / total_h))
        except Exception:
            pass


class BaseModalDialog(ctk.CTkToplevel):
    """Diálogo modal centrado y coherente con el sistema de diseño Fluent."""

    def __init__(self, parent, titulo, subtitulo="", ancho=440, alto=260, redimensionable=False):
        super().__init__(parent)
        self.parent = parent
        self.resultado = None

        self.title(titulo)
        self.configure(fg_color=PALETTE["canvas"])
        self.resizable(redimensionable, redimensionable)
        self.transient(parent)
        self.grab_set()

        self._ancho = ancho
        self._alto = alto
        aplicar_icono_ventana(self)
        sincronizar_barra_titulo_windows(self, ctk.get_appearance_mode().lower() == "dark")

        # Tarjeta interior
        self.card = ctk.CTkFrame(
            self,
            fg_color=PALETTE["card"],
            border_width=1,
            border_color=PALETTE["border"],
            corner_radius=12,
        )
        self.card.pack(fill="both", expand=True, padx=16, pady=16)

        # Cabecera del diálogo (arriba)
        hdr = ctk.CTkFrame(self.card, fg_color="transparent")
        hdr.pack(side="top", fill="x", padx=20, pady=(18, 6))

        ctk.CTkLabel(
            hdr,
            text=titulo,
            font=font(16, "bold"),
            text_color=PALETTE["text"],
            anchor="w",
        ).pack(fill="x")

        if subtitulo:
            ctk.CTkLabel(
                hdr,
                text=subtitulo,
                font=font(12),
                text_color=PALETTE["text_muted"],
                anchor="w",
                justify="left",
                wraplength=ancho - 76,
            ).pack(fill="x", pady=(4, 0))

        # Pie y divisor empaquetados con side="bottom" ANTES del body para nunca recortarse
        self.footer = ctk.CTkFrame(self.card, fg_color="transparent")
        self.footer.pack(side="bottom", fill="x", padx=20, pady=(12, 16))

        self._footer_divider = ctk.CTkFrame(self.card, height=1, fg_color=PALETTE["divider"])
        self._footer_divider.pack(side="bottom", fill="x", padx=20)

        self.lbl_error = ctk.CTkLabel(
            self.card,
            text="",
            font=font(12),
            text_color=PALETTE["danger_text"],
            anchor="w",
            justify="left",
            wraplength=ancho - 76,
        )
        self._error_visible = False

        # Cuerpo principal
        self.body = ctk.CTkFrame(self.card, fg_color="transparent")
        self.body.pack(side="top", fill="both", expand=True, padx=20, pady=(4, 12))

        self.bind("<Escape>", lambda _e: self.cerrar())
        self.protocol("WM_DELETE_WINDOW", self.cerrar)
        self.after_idle(self._ajustar_y_centrar)

    def _escala_ventana(self):
        try:
            return float(self._get_window_scaling())
        except Exception:
            return 1.0

    def _ajustar_y_centrar(self):
        if not self.winfo_exists():
            return
        self.update_idletasks()
        escala = max(self._escala_ventana(), 0.5)
        req_h_logico = int(self.winfo_reqheight() / escala) + 12
        req_w_logico = int(self.winfo_reqwidth() / escala)
        ancho_final = max(self._ancho, req_w_logico)
        alto_final = max(self._alto, req_h_logico)
        self._centrar(ancho_final, alto_final)

    def _centrar(self, ancho, alto):
        self.update_idletasks()
        escala = max(self._escala_ventana(), 0.5)
        ancho_px = int(ancho * escala)
        alto_px = int(alto * escala)
        try:
            px = self.parent.winfo_rootx()
            py = self.parent.winfo_rooty()
            pw = self.parent.winfo_width()
            ph = self.parent.winfo_height()
            x = px + max((pw - ancho_px) // 2, 0)
            y = py + max((ph - alto_px) // 2, 0)
        except Exception:
            sw = self.winfo_screenwidth()
            sh = self.winfo_screenheight()
            x = max((sw - ancho_px) // 2, 0)
            y = max((sh - alto_px) // 2, 0)
        self.geometry(f"{ancho}x{alto}+{x}+{y}")

    def mostrar_error(self, texto):
        self.lbl_error.configure(text=texto)
        if not self._error_visible:
            self.lbl_error.pack(
                side="bottom", fill="x", padx=20, pady=(0, 8), after=self._footer_divider
            )
            self._error_visible = True
            self._ajustar_y_centrar()

    def limpiar_error(self):
        self.lbl_error.configure(text="")
        if self._error_visible:
            self.lbl_error.pack_forget()
            self._error_visible = False

    def boton_primario(self, texto, comando, peligro=False, width=130):
        fg = PALETTE["danger_btn"] if peligro else PALETTE["primary"]
        hov = PALETTE["danger_btn_hover"] if peligro else PALETTE["primary_hover"]
        return ctk.CTkButton(
            self.footer,
            text=texto,
            command=comando,
            width=width,
            height=34,
            corner_radius=8,
            font=font(13, "bold"),
            fg_color=fg,
            hover_color=hov,
            text_color="#FFFFFF",
        )

    def boton_secundario(self, texto, comando, width=105):
        return ctk.CTkButton(
            self.footer,
            text=texto,
            command=comando,
            width=width,
            height=34,
            corner_radius=8,
            font=font(13),
            fg_color=PALETTE["btn_sec_bg"],
            hover_color=PALETTE["btn_sec_hover"],
            border_width=1,
            border_color=PALETTE["btn_sec_border"],
            text_color=PALETTE["btn_sec_text"],
        )

    def cerrar(self, resultado=None):
        self.resultado = resultado
        try:
            self.grab_release()
        except Exception:
            pass
        self.destroy()

    def esperar(self):
        self._ajustar_y_centrar()
        self.focus_force()
        self.wait_window()
        return self.resultado


class DialogoConfirmar(BaseModalDialog):
    """Confirmación modal flexible (2 o 3 opciones)."""

    def __init__(
        self,
        parent,
        titulo,
        mensaje,
        texto_confirmar="Confirmar",
        texto_cancelar="Cancelar",
        texto_secundario=None,
        peligro=False,
    ):
        super().__init__(parent, titulo, ancho=450, alto=225)
        ctk.CTkLabel(
            self.body,
            text=mensaje,
            font=font(13),
            text_color=PALETTE["text_secondary"],
            anchor="w",
            justify="left",
            wraplength=375,
        ).pack(fill="x", pady=(6, 0))

        self.boton_primario(
            texto_confirmar, lambda: self.cerrar("confirmar"), peligro=peligro, width=130
        ).pack(side="right")

        if texto_secundario:
            self.boton_secundario(
                texto_secundario, lambda: self.cerrar("secundario"), width=125
            ).pack(side="right", padx=(0, 8))

        if texto_cancelar:
            self.boton_secundario(
                texto_cancelar, lambda: self.cerrar("cancelar"), width=95
            ).pack(side="right", padx=(0, 8))

        if not peligro:
            self.bind("<Return>", lambda _e: self.cerrar("confirmar"))


class DialogoMensaje(BaseModalDialog):
    """Aviso o error modal propio (sustituye a messagebox)."""

    def __init__(self, parent, titulo, mensaje, tipo="info"):
        super().__init__(parent, titulo, ancho=430, alto=215)
        color = PALETTE["danger_text"] if tipo == "error" else PALETTE["text_secondary"]
        ctk.CTkLabel(
            self.body,
            text=mensaje,
            font=font(13),
            text_color=color,
            anchor="w",
            justify="left",
            wraplength=355,
        ).pack(fill="x", pady=(6, 0))

        self.boton_primario("Entendido", lambda: self.cerrar(True), width=115).pack(side="right")
        self.bind("<Return>", lambda _e: self.cerrar(True))


class DialogoNuevaAsignatura(BaseModalDialog):
    def __init__(self, parent, existentes):
        super().__init__(
            parent,
            titulo="Nueva asignatura",
            subtitulo="Se creará un libro Excel en la carpeta de asignaturas listo para calificar.",
            ancho=440,
            alto=265,
        )
        self.existentes = {e.lower() for e in existentes}

        ctk.CTkLabel(
            self.body,
            text="Nombre de la asignatura",
            font=font(12, "bold"),
            text_color=PALETTE["text_secondary"],
            anchor="w",
        ).pack(fill="x", pady=(6, 6))

        self.entry = ctk.CTkEntry(
            self.body,
            height=36,
            corner_radius=8,
            border_width=1,
            fg_color=PALETTE["input_bg"],
            border_color=PALETTE["input_border"],
            text_color=PALETTE["text"],
            font=font(13),
            placeholder_text="Ej. Matemáticas 3ºB",
        )
        self.entry.pack(fill="x")
        self.entry.bind("<FocusIn>", lambda _e: self.entry.configure(border_color=PALETTE["input_focus"], border_width=2))
        self.entry.bind("<FocusOut>", lambda _e: self.entry.configure(border_color=PALETTE["input_border"], border_width=1))
        self.entry.bind("<KeyRelease>", lambda _e: self.limpiar_error())
        self.entry.bind("<Return>", lambda _e: self._confirmar())
        self.after(40, self.entry.focus_set)

        self.boton_primario("Crear asignatura", self._confirmar, width=140).pack(side="right")
        self.boton_secundario("Cancelar", self.cerrar, width=95).pack(side="right", padx=(0, 8))

    def _confirmar(self):
        bruto = self.entry.get().strip()
        limpio = "".join(
            c for c in bruto if c.isalnum() or c in (" ", "-", "_", "º", "ª")
        ).strip()
        if not limpio:
            self.mostrar_error("Introduce un nombre válido para la asignatura.")
            return
        if limpio.lower() in self.existentes:
            self.mostrar_error("Ya existe una asignatura con ese nombre.")
            return
        self.cerrar(limpio)


class DialogoDuplicarAsignatura(BaseModalDialog):
    """Diálogo Fluent para duplicar la estructura de pruebas y pesos (con o sin alumnos)."""

    def __init__(self, parent, origen, existentes, n_pruebas, n_alumnos):
        super().__init__(
            parent,
            titulo="Duplicar asignatura",
            subtitulo=(
                f"Crea una nueva asignatura a partir de «{origen}» "
                f"({n_pruebas} pruebas, {n_alumnos} alumnos)."
            ),
            ancho=485,
            alto=405,
        )
        self.existentes = {e.lower() for e in existentes}

        ctk.CTkLabel(
            self.body,
            text="Nombre de la nueva asignatura",
            font=font(12, "bold"),
            text_color=PALETTE["text_secondary"],
            anchor="w",
        ).pack(fill="x", pady=(4, 5))

        self.entry = ctk.CTkEntry(
            self.body,
            height=36,
            corner_radius=8,
            border_width=1,
            fg_color=PALETTE["input_bg"],
            border_color=PALETTE["input_border"],
            text_color=PALETTE["text"],
            font=font(13),
            placeholder_text="Ej. Matemáticas 3ºB",
        )
        sugerido = f"{origen} - Copia"
        self.entry.insert(0, sugerido)
        self.entry.pack(fill="x")
        self.entry.bind(
            "<FocusIn>",
            lambda _e: self.entry.configure(border_color=PALETTE["input_focus"], border_width=2),
        )
        self.entry.bind(
            "<FocusOut>",
            lambda _e: self.entry.configure(border_color=PALETTE["input_border"], border_width=1),
        )
        self.entry.bind("<KeyRelease>", lambda _e: self.limpiar_error())
        self.entry.bind("<Return>", lambda _e: self._confirmar())

        ctk.CTkLabel(
            self.body,
            text="Contenido a copiar",
            font=font(12, "bold"),
            text_color=PALETTE["text_secondary"],
            anchor="w",
        ).pack(fill="x", pady=(14, 6))

        self.var_modo = tk.StringVar(value="solo_estructura")
        opciones = [
            (
                "solo_estructura",
                "Solo pruebas y pesos (sin alumnos)",
                "Ideal para crear otro grupo (ej. 3ºA → 3ºB) sin repetir los pesos.",
            ),
            (
                "alumnos_sin_notas",
                "Pruebas, pesos y alumnos (notas a 0)",
                "Conserva el mismo listado de clase listo para una nueva evaluación.",
            ),
            (
                "completa",
                "Copia completa (pruebas, alumnos y notas)",
                "Duplica exactamente todo el contenido actual.",
            ),
        ]

        for valor, titulo_op, desc_op in opciones:
            tarjeta = ctk.CTkFrame(
                self.body,
                fg_color=PALETTE["subtle"],
                border_width=1,
                border_color=PALETTE["border"],
                corner_radius=8,
            )
            tarjeta.pack(fill="x", pady=(0, 6))

            rb = ctk.CTkRadioButton(
                tarjeta,
                text=titulo_op,
                variable=self.var_modo,
                value=valor,
                font=font(12, "bold"),
                text_color=PALETTE["text"],
                fg_color=PALETTE["primary"],
                hover_color=PALETTE["primary_hover"],
                border_color=PALETTE["border_strong"],
                radiobutton_width=16,
                radiobutton_height=16,
            )
            rb.pack(anchor="w", padx=10, pady=(7, 1))

            lbl_d = ctk.CTkLabel(
                tarjeta,
                text=desc_op,
                font=font(11),
                text_color=PALETTE["text_muted"],
                anchor="w",
            )
            lbl_d.pack(anchor="w", padx=(32, 10), pady=(0, 7))
            lbl_d.bind("<Button-1>", lambda _e, v=valor: self.var_modo.set(v))

        self.after(40, lambda: (self.entry.focus_set(), self.entry.select_range(0, "end")))

        self.boton_primario("Duplicar", self._confirmar, width=125).pack(side="right")
        self.boton_secundario("Cancelar", self.cerrar, width=95).pack(side="right", padx=(0, 8))

    def _confirmar(self):
        bruto = self.entry.get().strip()
        limpio = "".join(
            c for c in bruto if c.isalnum() or c in (" ", "-", "_", "º", "ª")
        ).strip()
        if not limpio:
            self.mostrar_error("Introduce un nombre válido para la nueva asignatura.")
            return
        if limpio.lower() in self.existentes:
            self.mostrar_error("Ya existe una asignatura con ese nombre.")
            return
        self.cerrar({"nombre": limpio, "modo": self.var_modo.get()})


class DialogoAnadirAlumnos(BaseModalDialog):
    def __init__(self, parent):
        super().__init__(
            parent,
            titulo="Añadir alumnos",
            subtitulo="Escribe un nombre por línea o pega directamente la lista desde Excel o Word.",
            ancho=480,
            alto=420,
        )

        barra_info = ctk.CTkFrame(self.body, fg_color="transparent")
        barra_info.pack(fill="x", pady=(4, 6))

        ctk.CTkLabel(
            barra_info,
            text="Listado de alumnos",
            font=font(12, "bold"),
            text_color=PALETTE["text_secondary"],
        ).pack(side="left")

        self.badge_contador = ctk.CTkLabel(
            barra_info,
            text="0 líneas",
            font=font(11, "bold"),
            fg_color=PALETTE["primary_soft"],
            text_color=PALETTE["primary_text"],
            corner_radius=6,
            padx=8,
            pady=2,
        )
        self.badge_contador.pack(side="right")

        self.textbox = ctk.CTkTextbox(
            self.body,
            corner_radius=8,
            border_width=1,
            border_color=PALETTE["input_border"],
            fg_color=PALETTE["input_bg"],
            text_color=PALETTE["text"],
            font=font(13),
        )
        self.textbox.pack(fill="both", expand=True)
        self.textbox.bind("<KeyRelease>", self._actualizar_contador)
        self.textbox.bind("<<Paste>>", lambda _e: self.after(15, self._actualizar_contador))
        self.after(40, self.textbox.focus_set)

        self.boton_primario("Añadir a la lista", self._confirmar, width=140).pack(side="right")
        self.boton_secundario("Cancelar", self.cerrar, width=95).pack(side="right", padx=(0, 8))

    def _obtener_lineas(self):
        contenido = self.textbox.get("1.0", "end")
        return [l.strip() for l in contenido.splitlines() if l.strip()]

    def _actualizar_contador(self, _event=None):
        n = len(self._obtener_lineas())
        etiqueta = "1 alumno" if n == 1 else f"{n} alumnos"
        self.badge_contador.configure(text=etiqueta)
        if n > 0:
            self.limpiar_error()

    def _confirmar(self):
        lineas = self._obtener_lineas()
        if not lineas:
            self.mostrar_error("Introduce al menos un nombre de alumno.")
            return
        self.cerrar(lineas)


class DialogoNuevaPrueba(BaseModalDialog):
    def __init__(self, parent, evaluaciones_actuales):
        super().__init__(
            parent,
            titulo="Añadir prueba",
            subtitulo="Define el nombre de la prueba o tarea y su ponderación sobre el 100%.",
            ancho=450,
            alto=345,
        )
        self.nombres_existentes = {e["nombre"].lower() for e in evaluaciones_actuales}
        self.peso_actual = sum(e["peso"] for e in evaluaciones_actuales)

        # Nombre
        ctk.CTkLabel(
            self.body,
            text="Nombre de la prueba",
            font=font(12, "bold"),
            text_color=PALETTE["text_secondary"],
            anchor="w",
        ).pack(fill="x", pady=(6, 5))

        self.entry_nom = ctk.CTkEntry(
            self.body,
            height=36,
            corner_radius=8,
            border_width=1,
            fg_color=PALETTE["input_bg"],
            border_color=PALETTE["input_border"],
            text_color=PALETTE["text"],
            font=font(13),
            placeholder_text="Ej. Examen Tema 2, Práctica laboratorio",
        )
        self.entry_nom.pack(fill="x")
        self.entry_nom.bind("<FocusIn>", lambda _e: self.entry_nom.configure(border_color=PALETTE["input_focus"], border_width=2))
        self.entry_nom.bind("<FocusOut>", lambda _e: self.entry_nom.configure(border_color=PALETTE["input_border"], border_width=1))
        self.entry_nom.bind("<Return>", lambda _e: self.entry_peso.focus_set())

        # Peso y resumen restante
        fila_peso_hdr = ctk.CTkFrame(self.body, fg_color="transparent")
        fila_peso_hdr.pack(fill="x", pady=(14, 5))

        ctk.CTkLabel(
            fila_peso_hdr,
            text="Ponderación (%)",
            font=font(12, "bold"),
            text_color=PALETTE["text_secondary"],
        ).pack(side="left")

        restante = max(0.0, 100.0 - self.peso_actual)
        self.lbl_restante = ctk.CTkLabel(
            fila_peso_hdr,
            text=f"Disponible: {formatear_numero(restante)}%",
            font=font(11, "bold"),
            fg_color=PALETTE["primary_soft"],
            text_color=PALETTE["primary_text"],
            corner_radius=6,
            padx=8,
            pady=2,
        )
        self.lbl_restante.pack(side="right")

        fila_input = ctk.CTkFrame(self.body, fg_color="transparent")
        fila_input.pack(fill="x")

        self.entry_peso = ctk.CTkEntry(
            fila_input,
            width=120,
            height=36,
            corner_radius=8,
            border_width=1,
            fg_color=PALETTE["input_bg"],
            border_color=PALETTE["input_border"],
            text_color=PALETTE["text"],
            font=font(13),
            justify="center",
            placeholder_text=formatear_numero(restante) if restante > 0 else "20",
        )
        self.entry_peso.pack(side="left")
        self.entry_peso.bind("<FocusIn>", lambda _e: self.entry_peso.configure(border_color=PALETTE["input_focus"], border_width=2))
        self.entry_peso.bind("<FocusOut>", lambda _e: self.entry_peso.configure(border_color=PALETTE["input_border"], border_width=1))
        self.entry_peso.bind("<KeyRelease>", self._actualizar_preview)
        self.entry_peso.bind("<Return>", lambda _e: self._confirmar())

        self.lbl_preview = ctk.CTkLabel(
            fila_input,
            text=f"Peso actual configurado: {formatear_numero(self.peso_actual)}%",
            font=font(12),
            text_color=PALETTE["text_muted"],
            anchor="w",
        )
        self.lbl_preview.pack(side="left", padx=(12, 0), fill="x", expand=True)

        self.after(40, self.entry_nom.focus_set)

        self.boton_primario("Añadir prueba", self._confirmar, width=130).pack(side="right")
        self.boton_secundario("Cancelar", self.cerrar, width=95).pack(side="right", padx=(0, 8))

    def _actualizar_preview(self, _event=None):
        self.limpiar_error()
        txt = self.entry_peso.get().replace(",", ".").strip()
        if not txt:
            restante = max(0.0, 100.0 - self.peso_actual)
            self.lbl_restante.configure(
                text=f"Disponible: {formatear_numero(restante)}%",
                fg_color=PALETTE["primary_soft"],
                text_color=PALETTE["primary_text"],
            )
            self.lbl_preview.configure(
                text=f"Peso actual configurado: {formatear_numero(self.peso_actual)}%"
            )
            return
        try:
            p = float(txt)
        except ValueError:
            self.lbl_preview.configure(text="Introduce un número válido")
            return
        nuevo_total = self.peso_actual + p
        if abs(nuevo_total - 100.0) < 0.01:
            self.lbl_restante.configure(
                text="Completa 100%",
                fg_color=PALETTE["success_bg"],
                text_color=PALETTE["success_text"],
            )
            self.lbl_preview.configure(text="Nuevo total: 100% (asignatura completa)")
        elif nuevo_total < 100.0:
            queda = 100.0 - nuevo_total
            self.lbl_restante.configure(
                text=f"Quedará {formatear_numero(queda)}%",
                fg_color=PALETTE["warning_bg"],
                text_color=PALETTE["warning_text"],
            )
            self.lbl_preview.configure(
                text=f"Nuevo total: {formatear_numero(nuevo_total)}% (parcial)"
            )
        else:
            exceso = nuevo_total - 100.0
            self.lbl_restante.configure(
                text=f"Excede +{formatear_numero(exceso)}%",
                fg_color=PALETTE["danger_bg"],
                text_color=PALETTE["danger_text"],
            )
            self.lbl_preview.configure(
                text=f"Nuevo total: {formatear_numero(nuevo_total)}% (supera el 100%)"
            )

    def _confirmar(self):
        nom = self.entry_nom.get().strip()
        if not nom:
            self.mostrar_error("Escribe un nombre para la prueba.")
            return
        if nom.lower() in self.nombres_existentes:
            self.mostrar_error("Ya existe una prueba con ese nombre.")
            return
        try:
            peso = float(self.entry_peso.get().replace(",", ".").strip())
            if peso < 0:
                raise ValueError
        except ValueError:
            self.mostrar_error("Introduce un porcentaje válido mayor o igual que 0.")
            return
        self.cerrar({"nombre": nom, "peso": peso})


class DialogoEditarPruebas(BaseModalDialog):
    def __init__(self, parent, evaluaciones):
        super().__init__(
            parent,
            titulo="Editar pruebas y pesos",
            subtitulo="Renombra pruebas, ajusta porcentajes o marca para eliminar sin perder notas.",
            ancho=560,
            alto=460,
        )
        self.controles = []

        # Resumen vivo del peso total
        resumen_bar = ctk.CTkFrame(
            self.body,
            fg_color=PALETTE["subtle"],
            border_width=1,
            border_color=PALETTE["border"],
            corner_radius=8,
        )
        resumen_bar.pack(fill="x", pady=(2, 10))

        ctk.CTkLabel(
            resumen_bar,
            text="Peso total resultante",
            font=font(12, "bold"),
            text_color=PALETTE["text_secondary"],
        ).pack(side="left", padx=12, pady=8)

        self.lbl_total_badge = ctk.CTkLabel(
            resumen_bar,
            text="0% · Parcial",
            font=font(12, "bold"),
            corner_radius=6,
            padx=10,
            pady=3,
        )
        self.lbl_total_badge.pack(side="right", padx=12, pady=6)

        # Cabecera de columnas
        cols_hdr = ctk.CTkFrame(self.body, fg_color="transparent")
        cols_hdr.pack(fill="x", padx=6, pady=(0, 4))
        ctk.CTkLabel(
            cols_hdr, text="Prueba", font=font(11, "bold"), text_color=PALETTE["text_muted"], anchor="w"
        ).pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(
            cols_hdr, text="Peso (%)", font=font(11, "bold"), text_color=PALETTE["text_muted"], width=95
        ).pack(side="left", padx=(6, 0))
        ctk.CTkLabel(
            cols_hdr, text="Estado", font=font(11, "bold"), text_color=PALETTE["text_muted"], width=86
        ).pack(side="left", padx=(8, 4))

        self.scroll = ctk.CTkScrollableFrame(
            self.body,
            fg_color=PALETTE["subtle"],
            border_width=1,
            border_color=PALETTE["border"],
            corner_radius=8,
            scrollbar_button_color=PALETTE["scroll_thumb"],
            scrollbar_button_hover_color=PALETTE["scroll_hover"],
        )
        self.scroll.pack(fill="both", expand=True)

        for ev in evaluaciones:
            fila = ctk.CTkFrame(
                self.scroll,
                fg_color=PALETTE["card"],
                border_width=1,
                border_color=PALETTE["border"],
                corner_radius=8,
            )
            fila.pack(fill="x", padx=4, pady=4)

            ent_nom = ctk.CTkEntry(
                fila,
                height=32,
                corner_radius=6,
                border_width=1,
                fg_color=PALETTE["input_bg"],
                border_color=PALETTE["input_border"],
                text_color=PALETTE["text"],
                font=font(13),
            )
            ent_nom.insert(0, ev["nombre"])
            ent_nom.pack(side="left", fill="x", expand=True, padx=(8, 6), pady=7)

            ent_peso = ctk.CTkEntry(
                fila,
                width=74,
                height=32,
                corner_radius=6,
                border_width=1,
                fg_color=PALETTE["input_bg"],
                border_color=PALETTE["input_border"],
                text_color=PALETTE["text"],
                font=font(13),
                justify="center",
            )
            ent_peso.insert(0, formatear_numero(ev["peso"]))
            ent_peso.pack(side="left", padx=(0, 4), pady=7)

            ctk.CTkLabel(
                fila, text="%", font=font(12, "bold"), text_color=PALETTE["text_muted"], width=16
            ).pack(side="left", padx=(0, 6))

            estado_del = {"marcado": False}

            btn_del = ctk.CTkButton(
                fila,
                text="Eliminar",
                width=76,
                height=30,
                corner_radius=6,
                font=font(12),
                fg_color=PALETTE["btn_sec_bg"],
                hover_color=PALETTE["danger_hover"],
                border_width=1,
                border_color=PALETTE["btn_sec_border"],
                text_color=PALETTE["text_secondary"],
            )
            btn_del.pack(side="left", padx=(0, 8), pady=7)

            def _toggle_del(st=estado_del, b=btn_del, en=ent_nom, ep=ent_peso, f=fila):
                st["marcado"] = not st["marcado"]
                if st["marcado"]:
                    b.configure(
                        text="Restaurar",
                        fg_color=PALETTE["danger_bg"],
                        text_color=PALETTE["danger_text"],
                        border_color=PALETTE["danger_text"],
                    )
                    en.configure(state="disabled", text_color=PALETTE["text_muted"])
                    ep.configure(state="disabled", text_color=PALETTE["text_muted"])
                    f.configure(border_color=PALETTE["danger_text"])
                else:
                    b.configure(
                        text="Eliminar",
                        fg_color=PALETTE["btn_sec_bg"],
                        text_color=PALETTE["text_secondary"],
                        border_color=PALETTE["btn_sec_border"],
                    )
                    en.configure(state="normal", text_color=PALETTE["text"])
                    ep.configure(state="normal", text_color=PALETTE["text"])
                    f.configure(border_color=PALETTE["border"])
                self._actualizar_total()

            btn_del.configure(command=_toggle_del)
            ent_peso.bind("<KeyRelease>", self._actualizar_total)
            ent_nom.bind("<KeyRelease>", lambda _e: self.limpiar_error())

            self.controles.append((ev["nombre"], ent_nom, ent_peso, estado_del))

        self._actualizar_total()

        self.boton_primario("Aplicar cambios", self._confirmar, width=140).pack(side="right")
        self.boton_secundario("Cancelar", self.cerrar, width=95).pack(side="right", padx=(0, 8))

    def _actualizar_total(self, _event=None):
        self.limpiar_error()
        total = 0.0
        invalido = False
        for _orig, _en, ep, st in self.controles:
            if st["marcado"]:
                continue
            txt = ep.get().replace(",", ".").strip()
            if not txt:
                continue
            try:
                v = float(txt)
                if v < 0:
                    invalido = True
                else:
                    total += v
            except ValueError:
                invalido = True

        if invalido:
            self.lbl_total_badge.configure(
                text="Revisa los porcentajes",
                fg_color=PALETTE["danger_bg"],
                text_color=PALETTE["danger_text"],
            )
            return

        if abs(total - 100.0) < 0.01:
            estado, bg, fg = "Completa", PALETTE["success_bg"], PALETTE["success_text"]
        elif total < 100.0:
            estado, bg, fg = "Parcial", PALETTE["warning_bg"], PALETTE["warning_text"]
        else:
            estado, bg, fg = "Excede", PALETTE["danger_bg"], PALETTE["danger_text"]

        self.lbl_total_badge.configure(
            text=f"{formatear_numero(total)}%  ·  {estado}",
            fg_color=bg,
            text_color=fg,
        )

    def _confirmar(self):
        nuevas_evals = []
        mapeo_nombres = {}
        vistos = set()

        for orig_nom, e_nom, e_peso, st in self.controles:
            if st["marcado"]:
                continue
            nuevo_nom = e_nom.get().strip()
            if not nuevo_nom:
                self.mostrar_error("Ninguna prueba activa puede quedar sin nombre.")
                return
            clave = nuevo_nom.lower()
            if clave in vistos:
                self.mostrar_error(f"Nombre duplicado: '{nuevo_nom}'.")
                return
            try:
                nuevo_peso = float(e_peso.get().replace(",", ".").strip())
                if nuevo_peso < 0:
                    raise ValueError
            except ValueError:
                self.mostrar_error(f"Porcentaje inválido en '{nuevo_nom}'.")
                return

            vistos.add(clave)
            nuevas_evals.append({"nombre": nuevo_nom, "peso": nuevo_peso})
            mapeo_nombres[orig_nom] = nuevo_nom

        self.cerrar((nuevas_evals, mapeo_nombres))


class DialogoHistorial(BaseModalDialog):
    """Diálogo Fluent para consultar y restaurar copias automáticas recientes."""

    def __init__(self, parent, asignatura, respaldos):
        super().__init__(
            parent,
            titulo="Historial y restauración",
            subtitulo=(
                f"Últimas copias automáticas de «{asignatura}» "
                f"(se conservan hasta {MAX_BACKUPS} versiones anteriores al guardar)."
            ),
            ancho=540,
            alto=420,
        )

        if not respaldos:
            cont = ctk.CTkFrame(self.body, fg_color="transparent")
            cont.pack(expand=True, pady=48)
            ctk.CTkLabel(
                cont,
                text="Todavía no hay copias anteriores",
                font=font(14, "bold"),
                text_color=PALETTE["text"],
            ).pack()
            ctk.CTkLabel(
                cont,
                text=(
                    "Cada vez que guardes cambios en esta asignatura,\n"
                    "la versión anterior se guardará automáticamente aquí."
                ),
                font=font(12),
                text_color=PALETTE["text_muted"],
                justify="center",
            ).pack(pady=(6, 0))
        else:
            lista = ctk.CTkScrollableFrame(
                self.body,
                fg_color=PALETTE["subtle"],
                border_width=1,
                border_color=PALETTE["border"],
                corner_radius=8,
                scrollbar_button_color=PALETTE["scroll_thumb"],
                scrollbar_button_hover_color=PALETTE["scroll_hover"],
            )
            lista.pack(fill="both", expand=True, pady=(4, 0))

            for idx, item in enumerate(respaldos):
                fila = ctk.CTkFrame(
                    lista,
                    fg_color=PALETTE["card"],
                    border_width=1,
                    border_color=PALETTE["border"],
                    corner_radius=8,
                )
                fila.pack(fill="x", padx=4, pady=4)

                info_izq = ctk.CTkFrame(fila, fg_color="transparent")
                info_izq.pack(side="left", fill="both", expand=True, padx=12, pady=9)

                cab = ctk.CTkFrame(info_izq, fg_color="transparent")
                cab.pack(fill="x")
                ctk.CTkLabel(
                    cab,
                    text=item["fecha_str"],
                    font=font(13, "bold"),
                    text_color=PALETTE["text"],
                    anchor="w",
                ).pack(side="left")

                if idx == 0:
                    ctk.CTkLabel(
                        cab,
                        text="Más reciente",
                        font=font(10, "bold"),
                        fg_color=PALETTE["primary_soft"],
                        text_color=PALETTE["primary_text"],
                        corner_radius=5,
                        padx=6,
                        pady=1,
                    ).pack(side="left", padx=(8, 0))

                ctk.CTkLabel(
                    info_izq,
                    text=item["resumen"],
                    font=font(11),
                    text_color=PALETTE["text_muted"],
                    anchor="w",
                ).pack(fill="x", pady=(2, 0))

                ctk.CTkButton(
                    fila,
                    text="Restaurar",
                    width=92,
                    height=30,
                    corner_radius=7,
                    font=font(12, "bold"),
                    fg_color=PALETTE["btn_sec_bg"],
                    hover_color=PALETTE["primary_soft"],
                    border_width=1,
                    border_color=PALETTE["btn_sec_border"],
                    text_color=PALETTE["primary_text"],
                    command=lambda r=item: self.cerrar(r),
                ).pack(side="right", padx=10, pady=10)

        self.boton_secundario("Cerrar", self.cerrar, width=95).pack(side="right")


def parsear_version(tag):
    limpio = str(tag or "").strip().lstrip("vV")
    partes = []
    for segmento in limpio.split("."):
        digitos = "".join(c for c in segmento if c.isdigit())
        partes.append(int(digitos) if digitos else 0)
    while len(partes) < 3:
        partes.append(0)
    return tuple(partes[:3])


def consultar_ultima_release():
    req = urllib.request.Request(
        GITHUB_API_LATEST,
        headers={
            "Accept": "application/vnd.github+json",
            "User-Agent": f"CuadernoDelProfesor/{APP_VERSION}",
        },
    )
    with urllib.request.urlopen(req, timeout=8) as resp:
        datos = json.loads(resp.read().decode("utf-8"))

    tag = datos.get("tag_name", "").strip()
    if not tag:
        return None

    url_exe = None
    for asset in datos.get("assets", []):
        if str(asset.get("name", "")).lower() == "cuaderno_profesor.exe":
            url_exe = asset.get("browser_download_url")
            break

    return {
        "version": tag.lstrip("vV"),
        "tag": tag,
        "notas": (datos.get("body") or "Mejoras generales y correcciones.").strip(),
        "url_pagina": datos.get("html_url")
        or f"https://github.com/{GITHUB_REPO}/releases/latest",
        "url_exe": url_exe,
    }


class DialogoActualizacion(BaseModalDialog):
    """Diálogo Fluent para descargar e instalar una nueva versión desde GitHub Releases."""

    def __init__(self, parent, info_release):
        self.info = info_release
        self._descargando = False
        super().__init__(
            parent,
            titulo=f"Actualización disponible (v{info_release['version']})",
            subtitulo=(
                f"Versión instalada: v{APP_VERSION}  →  Nueva versión: v{info_release['version']}. "
                "Tus archivos de Asignaturas_Excel no se modificarán."
            ),
            ancho=490,
            alto=355,
        )

        ctk.CTkLabel(
            self.body,
            text="Novedades de esta versión",
            font=font(12, "bold"),
            text_color=PALETTE["text_secondary"],
            anchor="w",
        ).pack(fill="x", pady=(4, 5))

        notas_box = ctk.CTkTextbox(
            self.body,
            height=115,
            corner_radius=8,
            border_width=1,
            border_color=PALETTE["border"],
            fg_color=PALETTE["subtle"],
            text_color=PALETTE["text"],
            font=font(12),
        )
        notas_box.pack(fill="both", expand=True)
        notas_box.insert("1.0", info_release["notas"])
        notas_box.configure(state="disabled")

        self.lbl_progreso = ctk.CTkLabel(
            self.body,
            text="",
            font=font(11),
            text_color=PALETTE["text_muted"],
            anchor="w",
        )
        self.lbl_progreso.pack(fill="x", pady=(10, 4))

        self.barra = ctk.CTkProgressBar(
            self.body,
            height=7,
            corner_radius=4,
            fg_color=PALETTE["progress_track"],
            progress_color=PALETTE["primary"],
        )
        self.barra.set(0.0)
        self.barra.pack(fill="x")

        es_exe = getattr(sys, "frozen", False) and bool(info_release.get("url_exe"))
        texto_accion = "Actualizar ahora" if es_exe else "Abrir descarga"
        self.btn_actualizar = self.boton_primario(
            texto_accion, self._iniciar_actualizacion, width=150
        )
        self.btn_actualizar.pack(side="right")

        self.btn_cerrar = self.boton_secundario("Más tarde", self._cancelar, width=105)
        self.btn_cerrar.pack(side="right", padx=(0, 8))

    def _cancelar(self):
        if not self._descargando:
            self.cerrar(False)

    def _iniciar_actualizacion(self):
        if self._descargando:
            return

        if not getattr(sys, "frozen", False) or not self.info.get("url_exe"):
            webbrowser.open(self.info["url_pagina"])
            self.cerrar(False)
            return

        if not self.parent._confirmar_cambios_pendientes("instalar la actualización"):
            return

        self._descargando = True
        self.limpiar_error()
        self.btn_actualizar.configure(state="disabled", text="Descargando...")
        self.btn_cerrar.configure(state="disabled")
        self.lbl_progreso.configure(text="Conectando con GitHub Releases...")

        threading.Thread(target=self._descargar_e_instalar, daemon=True).start()

    def _actualizar_ui_progreso(self, fraccion, texto):
        if not self.winfo_exists():
            return
        self.barra.set(max(0.0, min(1.0, fraccion)))
        self.lbl_progreso.configure(text=texto)

    def _fallo_descarga(self, mensaje):
        if not self.winfo_exists():
            return
        self._descargando = False
        self.btn_actualizar.configure(state="normal", text="Reintentar")
        self.btn_cerrar.configure(state="normal")
        self.lbl_progreso.configure(text="")
        self.mostrar_error(mensaje)

    def _descargar_e_instalar(self):
        destino_tmp = os.path.join(BASE_DIR, "Cuaderno_Profesor_nuevo.exe")
        try:
            req = urllib.request.Request(
                self.info["url_exe"],
                headers={"User-Agent": f"CuadernoDelProfesor/{APP_VERSION}"},
            )
            with urllib.request.urlopen(req, timeout=30) as resp:
                total = int(resp.headers.get("Content-Length") or 0)
                descargado = 0
                with open(destino_tmp, "wb") as f:
                    while True:
                        bloque = resp.read(65536)
                        if not bloque:
                            break
                        f.write(bloque)
                        descargado += len(bloque)
                        if total > 0:
                            pct = descargado / total
                            mb_d = descargado / (1024 * 1024)
                            mb_t = total / (1024 * 1024)
                            self.after(
                                0,
                                self._actualizar_ui_progreso,
                                pct,
                                f"Descargando... {mb_d:.1f} MB / {mb_t:.1f} MB ({pct * 100:.0f}%)",
                            )
                        else:
                            mb_d = descargado / (1024 * 1024)
                            self.after(
                                0,
                                self._actualizar_ui_progreso,
                                0.5,
                                f"Descargando... {mb_d:.1f} MB",
                            )

            self.after(
                0,
                self._actualizar_ui_progreso,
                1.0,
                "Aplicando actualización y reiniciando...",
            )
            self.after(250, lambda: self._ejecutar_reemplazo(destino_tmp))
        except Exception as e:
            if os.path.exists(destino_tmp):
                try:
                    os.remove(destino_tmp)
                except Exception:
                    pass
            self.after(0, self._fallo_descarga, f"No se pudo descargar la actualización: {e}")

    def _ejecutar_reemplazo(self, exe_nuevo):
        exe_actual = sys.executable
        bat_path = os.path.join(tempfile.gettempdir(), "actualizar_cuaderno_profesor.bat")
        script = (
            "@echo off\r\n"
            "chcp 65001 >nul\r\n"
            "setlocal\r\n"
            "set /a intentos=0\r\n"
            ":espera\r\n"
            "set /a intentos+=1\r\n"
            "if %intentos% gtr 25 goto fin\r\n"
            "ping 127.0.0.1 -n 2 >nul\r\n"
            f'move /Y "{exe_nuevo}" "{exe_actual}" >nul 2>&1\r\n'
            "if errorlevel 1 goto espera\r\n"
            f'start "" "{exe_actual}"\r\n'
            ":fin\r\n"
            'del "%~f0"\r\n'
        )
        try:
            with open(bat_path, "w", encoding="utf-8") as f:
                f.write(script)
            creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
            subprocess.Popen(
                ["cmd", "/c", bat_path],
                creationflags=creation_flags,
                close_fds=True,
            )
            self.cerrar(True)
            self.parent.destroy()
        except Exception as e:
            self._fallo_descarga(f"Error al aplicar la actualización: {e}")


# ---------------------------------------------------------------------------
# Aplicación principal
# ---------------------------------------------------------------------------
class GestorNotasApp(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("Cuaderno del Profesor")
        self.geometry("1260x760")
        self.minsize(1120, 620)
        self.configure(fg_color=PALETTE["canvas"])

        aplicar_icono_ventana(self)
        sincronizar_barra_titulo_windows(self, False)

        if not os.path.exists(CARPETA_DATOS):
            os.makedirs(CARPETA_DATOS)

        self.tema_oscuro = False
        self.asignatura_actual = None
        self.evaluaciones = []   # [{"nombre": str, "peso": float}]
        self.alumnos = []        # [{"nombre": str, "notas": {eval_nombre: float}}]
        self.cambios_sin_guardar = False
        self.celdas_matriz = []  # [[CTkEntry, ...], ...] para navegación tipo Excel
        self._toast_frame = None
        self._toast_job = None
        self._bloqueo_combo = False
        self._texto_busqueda = ""
        self.filtro_estado = "todos"   # "todos" | "aprobados" | "suspensos"
        self.orden_columna = None      # None | "nombre" | "media" | "aporte" | ("eval", str)
        self.orden_asc = True
        self._historial_undo = []      # [(evals, alumnos, descripcion), ...]
        self._entry_renombrando = None
        self._actualizacion_disponible = None

        self._construir_interfaz()
        self._vincular_atajos()
        self._cargar_lista_asignaturas()

        self.protocol("WM_DELETE_WINDOW", self._al_cerrar)
        self.after(2500, lambda: self._comprobar_actualizaciones(silencioso=True))

    # -----------------------------------------------------------------------
    # Construcción de la interfaz
    # -----------------------------------------------------------------------
    def _construir_interfaz(self):
        # 1. CABECERA SUPERIOR A ANCHO COMPLETO
        header_wrap = ctk.CTkFrame(self, fg_color=PALETTE["card"], corner_radius=0)
        header_wrap.pack(fill="x", side="top")

        header = ctk.CTkFrame(header_wrap, fg_color="transparent", height=62)
        header.pack(fill="x", padx=20, pady=10)

        # Izquierda: Insignia CP + Título + Selector + Acciones secundarias
        left_grp = ctk.CTkFrame(header, fg_color="transparent")
        left_grp.pack(side="left", fill="y")

        badge_cp = ctk.CTkFrame(
            left_grp,
            width=34,
            height=34,
            corner_radius=9,
            fg_color=PALETTE["primary"],
        )
        badge_cp.pack(side="left", padx=(0, 10))
        badge_cp.pack_propagate(False)
        ctk.CTkLabel(
            badge_cp,
            text="CP",
            font=font(13, "bold"),
            text_color="#FFFFFF",
        ).pack(expand=True)

        ctk.CTkLabel(
            left_grp,
            text="Cuaderno del Profesor",
            font=font(16, "bold"),
            text_color=PALETTE["text"],
        ).pack(side="left", padx=(0, 14))

        ctk.CTkFrame(
            left_grp, width=1, height=24, fg_color=PALETTE["border"]
        ).pack(side="left", padx=(0, 14))

        self.combo_asignaturas = ctk.CTkComboBox(
            left_grp,
            width=218,
            height=34,
            corner_radius=8,
            border_width=1,
            fg_color=PALETTE["input_bg"],
            border_color=PALETTE["btn_sec_border"],
            button_color=PALETTE["subtle"],
            button_hover_color=PALETTE["btn_sec_hover"],
            dropdown_fg_color=PALETTE["card"],
            dropdown_hover_color=PALETTE["btn_sec_hover"],
            dropdown_text_color=PALETTE["text"],
            text_color=PALETTE["text"],
            font=font(13),
            dropdown_font=font(13),
            state="readonly",
            command=self._al_seleccionar_combo,
        )
        self.combo_asignaturas.pack(side="left", padx=(0, 8))

        self._crear_boton_secundario(
            left_grp, "+ Nueva", self._nueva_asignatura, width=78
        ).pack(side="left", padx=(0, 6))

        self.btn_duplicar_asignatura = self._crear_boton_secundario(
            left_grp, "Duplicar", self._duplicar_asignatura, width=76
        )
        self.btn_duplicar_asignatura.pack(side="left", padx=(0, 6))

        self._crear_boton_secundario(
            left_grp, "Importar", self._importar_excel, width=78
        ).pack(side="left", padx=(0, 6))

        self.btn_eliminar_asignatura = ctk.CTkButton(
            left_grp,
            text="Eliminar",
            width=74,
            height=34,
            corner_radius=8,
            font=font(13),
            fg_color=PALETTE["btn_sec_bg"],
            hover_color=PALETTE["danger_hover"],
            border_width=1,
            border_color=PALETTE["btn_sec_border"],
            text_color=PALETTE["btn_sec_text"],
            command=self._eliminar_asignatura,
        )
        self.btn_eliminar_asignatura.pack(side="left")
        self.btn_eliminar_asignatura.bind(
            "<Enter>",
            lambda _e: self.btn_eliminar_asignatura.configure(text_color=PALETTE["danger_text"])
            if self.btn_eliminar_asignatura.cget("state") == "normal"
            else None,
        )
        self.btn_eliminar_asignatura.bind(
            "<Leave>",
            lambda _e: self.btn_eliminar_asignatura.configure(text_color=PALETTE["btn_sec_text"])
            if self.btn_eliminar_asignatura.cget("state") == "normal"
            else None,
        )

        # Derecha: Estado guardado + Carpeta + Tema + Guardar Excel (azul primario)
        right_grp = ctk.CTkFrame(header, fg_color="transparent")
        right_grp.pack(side="right", fill="y")

        self.btn_guardar = ctk.CTkButton(
            right_grp,
            text="Guardar Excel",
            width=126,
            height=34,
            corner_radius=8,
            font=font(13, "bold"),
            fg_color=PALETTE["primary"],
            hover_color=PALETTE["primary_hover"],
            text_color="#FFFFFF",
            command=self._guardar_excel,
        )
        self.btn_guardar.pack(side="right")

        self.btn_tema = ctk.CTkButton(
            right_grp,
            text="☾",
            width=36,
            height=34,
            corner_radius=8,
            font=font(15),
            fg_color=PALETTE["btn_sec_bg"],
            hover_color=PALETTE["btn_sec_hover"],
            border_width=1,
            border_color=PALETTE["btn_sec_border"],
            text_color=PALETTE["btn_sec_text"],
            command=self._alternar_tema,
        )
        self.btn_tema.pack(side="right", padx=(0, 8))

        self._crear_boton_secundario(
            right_grp, "Carpeta", self._abrir_carpeta_excel, width=82
        ).pack(side="right", padx=(0, 8))

        self.pill_estado = ctk.CTkLabel(
            right_grp,
            text="✓ Guardado",
            font=font(12, "bold"),
            fg_color=PALETTE["success_bg"],
            text_color=PALETTE["success_text"],
            corner_radius=8,
            padx=11,
            pady=5,
        )
        self.pill_estado.pack(side="right", padx=(0, 10))

        # Botón discreto de actualización (solo visible si existe nueva versión en GitHub)
        self.btn_actualizacion = ctk.CTkButton(
            right_grp,
            text="↑ Actualizar",
            width=102,
            height=30,
            corner_radius=8,
            font=font(12, "bold"),
            fg_color=PALETTE["primary_soft"],
            hover_color=PALETTE["primary_border"],
            border_width=1,
            border_color=PALETTE["primary_border"],
            text_color=PALETTE["primary_text"],
            command=self._abrir_dialogo_actualizacion,
        )

        # Divisor inferior de cabecera
        ctk.CTkFrame(header_wrap, height=1, fg_color=PALETTE["border"]).pack(fill="x")

        # 2. BARRA INFERIOR LIMPIA (empaquetada antes del centro para no recortarse)
        footer_wrap = ctk.CTkFrame(self, fg_color=PALETTE["card"], corner_radius=0)
        footer_wrap.pack(fill="x", side="bottom")
        ctk.CTkFrame(footer_wrap, height=1, fg_color=PALETTE["border"]).pack(fill="x")

        footer = ctk.CTkFrame(footer_wrap, fg_color="transparent", height=34)
        footer.pack(fill="x", padx=20, pady=6)

        ctk.CTkLabel(
            footer,
            text="Enter / ↑↓ navegar  ·  Doble clic renombrar  ·  Ctrl+Z deshacer  ·  Ctrl+S guardar",
            font=font(11),
            text_color=PALETTE["text_muted"],
            anchor="w",
        ).pack(side="left")

        self.lbl_version = ctk.CTkLabel(
            footer,
            text=f"v{APP_VERSION}",
            font=font(11),
            text_color=PALETTE["text_muted"],
            cursor="hand2",
            anchor="e",
        )
        self.lbl_version.pack(side="right", padx=(12, 0))
        self.lbl_version.bind(
            "<Button-1>", lambda _e: self._comprobar_actualizaciones(silencioso=False)
        )
        self.lbl_version.bind(
            "<Enter>", lambda _e: self.lbl_version.configure(text_color=PALETTE["primary_text"])
        )
        self.lbl_version.bind(
            "<Leave>", lambda _e: self.lbl_version.configure(text_color=PALETTE["text_muted"])
        )

        self.lbl_archivo_activo = ctk.CTkLabel(
            footer,
            text="Sin archivo activo",
            font=font(11, "bold"),
            text_color=PALETTE["text_secondary"],
            anchor="e",
        )
        self.lbl_archivo_activo.pack(side="right")

        # 3. CONTENEDOR CENTRAL
        main_area = ctk.CTkFrame(self, fg_color="transparent")
        main_area.pack(fill="both", expand=True, padx=20, pady=(14, 12))

        # 3A. TIRA COMPACTA DE 4 TARJETAS KPI
        kpi_strip = ctk.CTkFrame(main_area, fg_color="transparent")
        kpi_strip.pack(fill="x", pady=(0, 12))
        for i in range(4):
            kpi_strip.grid_columnconfigure(i, weight=1, uniform="kpi")

        # KPI 1: Alumnos
        c1 = self._crear_tarjeta_kpi(kpi_strip, 0, "Alumnos")
        self.kpi_alumnos_val = ctk.CTkLabel(
            c1, text="0", font=font(24, "bold"), text_color=PALETTE["text"], anchor="w"
        )
        self.kpi_alumnos_val.pack(fill="x", pady=(2, 0))
        self.kpi_alumnos_sub = ctk.CTkLabel(
            c1, text="Sin pruebas", font=font(11), text_color=PALETTE["text_muted"], anchor="w"
        )
        self.kpi_alumnos_sub.pack(fill="x", pady=(2, 0))

        # KPI 2: Media de clase
        c2 = self._crear_tarjeta_kpi(kpi_strip, 1, "Media de clase")
        self.kpi_media_val = ctk.CTkLabel(
            c2, text="—", font=font(24, "bold"), text_color=PALETTE["text_muted"], anchor="w"
        )
        self.kpi_media_val.pack(fill="x", pady=(2, 0))
        self.kpi_media_sub = ctk.CTkLabel(
            c2, text="Sobre 10 (tu parte)", font=font(11), text_color=PALETTE["text_muted"], anchor="w"
        )
        self.kpi_media_sub.pack(fill="x", pady=(2, 0))

        # KPI 3: Aprobados (>=5) con porcentaje y barra de progreso sutil
        c3 = self._crear_tarjeta_kpi(kpi_strip, 2, "Aprobados (≥5)")
        fila_apr = ctk.CTkFrame(c3, fg_color="transparent")
        fila_apr.pack(fill="x", pady=(2, 0))
        self.kpi_aprobados_val = ctk.CTkLabel(
            fila_apr, text="0", font=font(24, "bold"), text_color=PALETTE["text"], anchor="w"
        )
        self.kpi_aprobados_val.pack(side="left")
        self.kpi_aprobados_pct = ctk.CTkLabel(
            fila_apr,
            text="0%",
            font=font(11, "bold"),
            fg_color=PALETTE["chip_bg"],
            text_color=PALETTE["chip_text"],
            corner_radius=6,
            padx=7,
            pady=2,
        )
        self.kpi_aprobados_pct.pack(side="right", pady=(4, 0))

        self.kpi_barra_aprobados = ctk.CTkProgressBar(
            c3,
            height=6,
            corner_radius=3,
            fg_color=PALETTE["progress_track"],
            progress_color=PALETTE["success_bar"],
        )
        self.kpi_barra_aprobados.set(0.0)
        self.kpi_barra_aprobados.pack(fill="x", pady=(6, 0))

        self.kpi_aprobados_sub = ctk.CTkLabel(
            c3, text="Sin alumnos", font=font(11), text_color=PALETTE["text_muted"], anchor="w"
        )
        self.kpi_aprobados_sub.pack(fill="x", pady=(4, 0))

        # KPI 4: Peso configurado con etiqueta de estado
        c4 = self._crear_tarjeta_kpi(kpi_strip, 3, "Peso configurado")
        fila_peso = ctk.CTkFrame(c4, fg_color="transparent")
        fila_peso.pack(fill="x", pady=(2, 0))
        self.kpi_peso_val = ctk.CTkLabel(
            fila_peso, text="0%", font=font(24, "bold"), text_color=PALETTE["text"], anchor="w"
        )
        self.kpi_peso_val.pack(side="left")
        self.kpi_peso_badge = ctk.CTkLabel(
            fila_peso,
            text="Parcial",
            font=font(11, "bold"),
            fg_color=PALETTE["warning_bg"],
            text_color=PALETTE["warning_text"],
            corner_radius=6,
            padx=8,
            pady=2,
        )
        self.kpi_peso_badge.pack(side="right", pady=(4, 0))
        self.kpi_peso_sub = ctk.CTkLabel(
            c4, text="Máx. 0.0 pts al total", font=font(11), text_color=PALETTE["text_muted"], anchor="w"
        )
        self.kpi_peso_sub.pack(fill="x", pady=(2, 0))

        # 3B. TARJETA PRINCIPAL DE CALIFICACIONES
        self.tabla_card = ctk.CTkFrame(
            main_area,
            fg_color=PALETTE["card"],
            border_width=1,
            border_color=PALETTE["border"],
            corner_radius=12,
        )
        self.tabla_card.pack(fill="both", expand=True)

        # Barra superior interna de la tarjeta
        toolbar = ctk.CTkFrame(self.tabla_card, fg_color="transparent")
        toolbar.pack(fill="x", padx=16, pady=12)

        self.btn_add_alumnos = self._crear_boton_secundario(
            toolbar, "+ Añadir alumnos", self._anadir_alumnos_dialogo, width=136
        )
        self.btn_add_alumnos.pack(side="left", padx=(0, 8))

        self.btn_add_prueba = self._crear_boton_secundario(
            toolbar, "+ Añadir prueba", self._anadir_evaluacion, width=128
        )
        self.btn_add_prueba.pack(side="left", padx=(0, 8))

        self.btn_edit_pruebas = self._crear_boton_secundario(
            toolbar, "Editar pruebas y pesos", self._editar_evaluaciones_dialogo, width=158
        )
        self.btn_edit_pruebas.pack(side="left", padx=(0, 8))

        self.btn_historial = self._crear_boton_secundario(
            toolbar, "Historial", self._abrir_historial, width=84
        )
        self.btn_historial.pack(side="left")

        # Buscador instantáneo con botón limpiar
        search_box = ctk.CTkFrame(
            toolbar,
            fg_color=PALETTE["input_bg"],
            border_width=1,
            border_color=PALETTE["input_border"],
            corner_radius=8,
            height=34,
            width=260,
        )
        search_box.pack(side="right")
        search_box.pack_propagate(False)
        self._search_box = search_box

        ctk.CTkLabel(
            search_box,
            text="⌕",
            font=font(14),
            text_color=PALETTE["text_muted"],
            fg_color="transparent",
            width=22,
        ).pack(side="left", padx=(9, 0), pady=2)

        self.entry_buscar = ctk.CTkEntry(
            search_box,
            border_width=0,
            corner_radius=0,
            fg_color=PALETTE["input_bg"],
            text_color=PALETTE["text"],
            placeholder_text="Buscar alumno...",
            placeholder_text_color=PALETTE["text_muted"],
            font=font(12),
            height=26,
        )
        self.entry_buscar.pack(side="left", fill="x", expand=True, padx=(2, 6), pady=3)
        self.entry_buscar.bind(
            "<FocusIn>",
            lambda _e: search_box.configure(border_color=PALETTE["input_focus"], border_width=2),
        )
        self.entry_buscar.bind(
            "<FocusOut>",
            lambda _e: search_box.configure(border_color=PALETTE["input_border"], border_width=1),
        )
        self.entry_buscar.bind("<KeyRelease>", self._al_cambiar_busqueda)
        self.entry_buscar.bind("<Escape>", lambda _e: self._limpiar_busqueda())

        self.btn_limpiar_busqueda = ctk.CTkButton(
            search_box,
            text="✕",
            width=22,
            height=22,
            corner_radius=5,
            font=font(11),
            fg_color="transparent",
            hover_color=PALETTE["btn_sec_hover"],
            text_color=PALETTE["text_muted"],
            command=self._limpiar_busqueda,
        )

        # Pills de filtro rápido (Todos · Aprobados · Suspensos)
        filtro_bar = ctk.CTkFrame(
            toolbar,
            fg_color=PALETTE["subtle"],
            border_width=1,
            border_color=PALETTE["border"],
            corner_radius=8,
            height=34,
        )
        filtro_bar.pack(side="right", padx=(0, 10))

        self._botones_filtro = {}
        for clave, texto_btn, ancho_btn in [
            ("todos", "Todos", 62),
            ("aprobados", "Aprobados", 86),
            ("suspensos", "Suspensos", 86),
        ]:
            btn_f = ctk.CTkButton(
                filtro_bar,
                text=texto_btn,
                width=ancho_btn,
                height=26,
                corner_radius=6,
                font=font(12),
                fg_color="transparent",
                hover_color=PALETTE["btn_sec_hover"],
                text_color=PALETTE["text_secondary"],
                command=lambda c=clave: self._establecer_filtro_estado(c),
            )
            btn_f.pack(side="left", padx=3, pady=3)
            self._botones_filtro[clave] = btn_f
        self._refrescar_estilos_filtro()

        ctk.CTkFrame(self.tabla_card, height=1, fg_color=PALETTE["border"]).pack(fill="x")

        # Área de tabla con scroll 2D automático
        self.tabla = AutoScrollTableFrame(self.tabla_card)
        self.tabla.pack(fill="both", expand=True, padx=2, pady=(0, 4))

    def _crear_tarjeta_kpi(self, parent, col, titulo):
        pad_izq = 0 if col == 0 else 6
        pad_der = 0 if col == 3 else 6
        card = ctk.CTkFrame(
            parent,
            fg_color=PALETTE["card"],
            border_width=1,
            border_color=PALETTE["border"],
            corner_radius=12,
        )
        card.grid(row=0, column=col, sticky="nsew", padx=(pad_izq, pad_der))

        inner = ctk.CTkFrame(card, fg_color="transparent")
        inner.pack(fill="both", expand=True, padx=16, pady=12)

        ctk.CTkLabel(
            inner,
            text=titulo,
            font=font(12, "bold"),
            text_color=PALETTE["text_muted"],
            anchor="w",
        ).pack(fill="x")

        return inner

    def _crear_boton_secundario(self, parent, texto, comando, width=110):
        return ctk.CTkButton(
            parent,
            text=texto,
            width=width,
            height=34,
            corner_radius=8,
            font=font(13),
            fg_color=PALETTE["btn_sec_bg"],
            hover_color=PALETTE["btn_sec_hover"],
            border_width=1,
            border_color=PALETTE["btn_sec_border"],
            text_color=PALETTE["btn_sec_text"],
            command=comando,
        )

    def _vincular_atajos(self):
        self.bind_all("<Control-s>", lambda _e: self._atajo_guardar())
        self.bind_all("<Control-S>", lambda _e: self._atajo_guardar())
        self.bind_all("<Control-z>", lambda _e: self._atajo_deshacer())
        self.bind_all("<Control-Z>", lambda _e: self._atajo_deshacer())

    def _atajo_guardar(self):
        if self.asignatura_actual:
            self._guardar_excel()
        return "break"

    def _atajo_deshacer(self):
        # No interferir si hay un diálogo modal abierto, buscador o renombrado en línea
        if self.grab_current() is not None:
            return
        try:
            enfocado = self.focus_get()
            if enfocado == self.entry_buscar._entry:
                return
            if (
                self._entry_renombrando is not None
                and self._entry_renombrando.winfo_exists()
                and enfocado == self._entry_renombrando._entry
            ):
                return
        except Exception:
            pass
        if self.asignatura_actual:
            self._deshacer()
            return "break"

    # -----------------------------------------------------------------------
    # Deshacer (Ctrl+Z) y copias de seguridad automáticas (Historial)
    # -----------------------------------------------------------------------
    def _capturar_estado(self):
        evals_copia = [{"nombre": e["nombre"], "peso": e["peso"]} for e in self.evaluaciones]
        alumnos_copia = [
            {"nombre": a["nombre"], "notas": dict(a["notas"])} for a in self.alumnos
        ]
        return evals_copia, alumnos_copia

    def _registrar_undo(self, descripcion, estado=None):
        ev_c, al_c = estado if estado is not None else self._capturar_estado()
        self._historial_undo.append((ev_c, al_c, descripcion))
        if len(self._historial_undo) > MAX_UNDO_STEPS:
            self._historial_undo.pop(0)

    def _deshacer(self):
        if not self._historial_undo:
            self._mostrar_toast("Nada que deshacer", tipo="info", duracion_ms=2000)
            return
        ev_prev, al_prev, desc = self._historial_undo.pop()
        self.evaluaciones = ev_prev
        self.alumnos = al_prev
        self._marcar_sin_guardar(True)
        self._renderizar_tabla()
        self._mostrar_toast(f"Deshecho: {desc}", tipo="info")

    def _carpeta_backups_asignatura(self, nombre):
        return os.path.join(CARPETA_DATOS, ".backups", nombre)

    def _crear_respaldo_archivo(self, nombre, ruta_origen):
        if not ruta_origen or not os.path.exists(ruta_origen):
            return
        carpeta_bk = self._carpeta_backups_asignatura(nombre)
        try:
            os.makedirs(carpeta_bk, exist_ok=True)
            existentes = sorted(
                (f for f in os.listdir(carpeta_bk) if f.endswith(".xlsx")),
                reverse=True,
            )
            with open(ruta_origen, "rb") as f_act:
                bytes_actual = f_act.read()
            # Evitar duplicados idénticos si el archivo no cambió desde la última copia
            if existentes:
                ultimo_path = os.path.join(carpeta_bk, existentes[0])
                try:
                    with open(ultimo_path, "rb") as f_ult:
                        if f_ult.read() == bytes_actual:
                            return
                except Exception:
                    pass

            marca = datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:19]
            destino = os.path.join(carpeta_bk, f"{marca}.xlsx")
            shutil.copy2(ruta_origen, destino)

            # Conservar solo las últimas MAX_BACKUPS versiones
            todos = sorted(
                (f for f in os.listdir(carpeta_bk) if f.endswith(".xlsx")),
                reverse=True,
            )
            for antiguo in todos[MAX_BACKUPS:]:
                try:
                    os.remove(os.path.join(carpeta_bk, antiguo))
                except Exception:
                    pass
        except Exception:
            pass

    def _inspeccionar_resumen_excel(self, ruta):
        tam_kb = max(os.path.getsize(ruta) / 1024.0, 0.1)
        try:
            wb = openpyxl.load_workbook(ruta, data_only=True, read_only=True)
            try:
                ws = wb.active
                filas = list(ws.iter_rows(values_only=True))
            finally:
                wb.close()
            if not filas:
                return f"{tam_kb:.1f} KB"
            cab = filas[0]
            n_pruebas = 0
            for val in cab[1:]:
                if not val:
                    continue
                s = str(val).strip()
                if s.startswith("Media ") or s.startswith("Aporte "):
                    break
                n_pruebas += 1
            n_alumnos = sum(1 for r in filas[2:] if r and r[0] and str(r[0]).strip())
            t_al = "1 alumno" if n_alumnos == 1 else f"{n_alumnos} alumnos"
            t_pr = "1 prueba" if n_pruebas == 1 else f"{n_pruebas} pruebas"
            return f"{t_al} · {t_pr} · {tam_kb:.1f} KB"
        except Exception:
            return f"{tam_kb:.1f} KB"

    def _listar_respaldos(self, nombre):
        carpeta_bk = self._carpeta_backups_asignatura(nombre)
        if not os.path.isdir(carpeta_bk):
            return []
        archivos = sorted(
            (f for f in os.listdir(carpeta_bk) if f.endswith(".xlsx")),
            reverse=True,
        )
        respaldos = []
        for fname in archivos[:MAX_BACKUPS]:
            ruta = os.path.join(carpeta_bk, fname)
            base = fname[:-5]
            try:
                dt = datetime.strptime(base[:15], "%Y%m%d_%H%M%S")
                fecha_str = dt.strftime("%d/%m/%Y · %H:%M:%S")
            except ValueError:
                dt = datetime.fromtimestamp(os.path.getmtime(ruta))
                fecha_str = dt.strftime("%d/%m/%Y · %H:%M:%S")
            respaldos.append(
                {
                    "ruta": ruta,
                    "fecha_str": fecha_str,
                    "resumen": self._inspeccionar_resumen_excel(ruta),
                }
            )
        return respaldos

    def _abrir_historial(self):
        if not self.asignatura_actual:
            self._mostrar_toast("No hay ninguna asignatura seleccionada", tipo="warning")
            return
        nombre = self.asignatura_actual
        respaldos = self._listar_respaldos(nombre)
        elegido = DialogoHistorial(self, nombre, respaldos).esperar()
        if not elegido:
            return

        confirm = DialogoConfirmar(
            self,
            titulo="Restaurar versión anterior",
            mensaje=(
                f"¿Seguro que quieres restaurar la copia del {elegido['fecha_str']}?\n"
                "Se guardará primero una copia de tu versión actual por seguridad."
            ),
            texto_confirmar="Restaurar",
            texto_cancelar="Cancelar",
        ).esperar()
        if confirm != "confirmar":
            return

        ruta_actual = os.path.join(CARPETA_DATOS, f"{nombre}.xlsx")
        self._crear_respaldo_archivo(nombre, ruta_actual)
        try:
            shutil.copy2(elegido["ruta"], ruta_actual)
        except PermissionError:
            DialogoMensaje(
                self,
                "Archivo en uso",
                f"No se pudo restaurar «{nombre}.xlsx» porque está abierto en Excel.\n"
                "Ciérralo en Excel e inténtalo de nuevo.",
                tipo="error",
            ).esperar()
            return
        except Exception as e:
            DialogoMensaje(
                self, "Error al restaurar", f"No se pudo restaurar la copia:\n{e}", tipo="error"
            ).esperar()
            return

        self._cargar_asignatura(nombre)
        self._mostrar_toast(f"Restaurada versión del {elegido['fecha_str']}", tipo="success")

    # -----------------------------------------------------------------------
    # Tema, estado de guardado y notificaciones toast
    # -----------------------------------------------------------------------
    def _alternar_tema(self):
        self.tema_oscuro = not self.tema_oscuro
        ctk.set_appearance_mode("Dark" if self.tema_oscuro else "Light")
        self.btn_tema.configure(text="☀" if self.tema_oscuro else "☾")
        self.tabla.actualizar_tema()
        sincronizar_barra_titulo_windows(self, self.tema_oscuro)

    def _marcar_sin_guardar(self, sucio):
        self.cambios_sin_guardar = sucio
        if not self.asignatura_actual:
            self.pill_estado.configure(
                text="Sin asignatura",
                fg_color=PALETTE["chip_bg"],
                text_color=PALETTE["chip_text"],
            )
            return
        if sucio:
            self.pill_estado.configure(
                text="● Sin guardar",
                fg_color=PALETTE["warning_bg"],
                text_color=PALETTE["warning_text"],
            )
        else:
            self.pill_estado.configure(
                text="✓ Guardado",
                fg_color=PALETTE["success_bg"],
                text_color=PALETTE["success_text"],
            )

    def _mostrar_toast(self, mensaje, tipo="success", duracion_ms=3200):
        if self._toast_job is not None:
            try:
                self.after_cancel(self._toast_job)
            except Exception:
                pass
            self._toast_job = None

        if self._toast_frame is not None and self._toast_frame.winfo_exists():
            self._toast_frame.destroy()

        estilos = {
            "success": ("✓", PALETTE["success_bg"], PALETTE["success_text"]),
            "info": ("ℹ", PALETTE["primary_soft"], PALETTE["primary_text"]),
            "warning": ("●", PALETTE["warning_bg"], PALETTE["warning_text"]),
            "error": ("!", PALETTE["danger_bg"], PALETTE["danger_text"]),
        }
        icono, badge_bg, badge_fg = estilos.get(tipo, estilos["info"])

        toast = ctk.CTkFrame(
            self,
            fg_color=PALETTE["card"],
            border_width=1,
            border_color=PALETTE["border_strong"],
            corner_radius=10,
        )
        toast.place(relx=1.0, rely=1.0, x=-22, y=-52, anchor="se")
        toast.lift()

        ctk.CTkLabel(
            toast,
            text=icono,
            font=font(12, "bold"),
            fg_color=badge_bg,
            text_color=badge_fg,
            corner_radius=6,
            width=24,
            height=24,
        ).pack(side="left", padx=(10, 8), pady=9)

        ctk.CTkLabel(
            toast,
            text=mensaje,
            font=font(12, "bold"),
            text_color=PALETTE["text"],
        ).pack(side="left", padx=(0, 14), pady=9)

        self._toast_frame = toast
        self._toast_job = self.after(duracion_ms, self._ocultar_toast)

    def _ocultar_toast(self):
        self._toast_job = None
        if self._toast_frame is not None and self._toast_frame.winfo_exists():
            self._toast_frame.destroy()
        self._toast_frame = None

    # -----------------------------------------------------------------------
    # Actualizaciones automáticas (GitHub Releases)
    # -----------------------------------------------------------------------
    def _comprobar_actualizaciones(self, silencioso=True):
        if not silencioso:
            self._mostrar_toast("Buscando actualizaciones...", tipo="info", duracion_ms=2000)

        def _worker():
            try:
                info = consultar_ultima_release()
            except Exception:
                if not silencioso:
                    self.after(
                        0,
                        lambda: self._mostrar_toast(
                            "No se pudo comprobar si hay actualizaciones", tipo="warning"
                        ),
                    )
                return

            if info and parsear_version(info["version"]) > parsear_version(APP_VERSION):
                self.after(0, lambda: self._notificar_actualizacion(info, silencioso))
            elif not silencioso:
                self.after(
                    0,
                    lambda: self._mostrar_toast(
                        f"Tienes la última versión (v{APP_VERSION})", tipo="success"
                    ),
                )

        threading.Thread(target=_worker, daemon=True).start()

    def _notificar_actualizacion(self, info, silencioso):
        if not self.winfo_exists():
            return
        self._actualizacion_disponible = info
        self.btn_actualizacion.configure(text=f"↑ v{info['version']}")
        if not self.btn_actualizacion.winfo_ismapped():
            self.btn_actualizacion.pack(side="right", padx=(0, 8))
        if silencioso:
            self._mostrar_toast(
                f"Nueva versión v{info['version']} disponible", tipo="info", duracion_ms=4500
            )
        else:
            self._abrir_dialogo_actualizacion()

    def _abrir_dialogo_actualizacion(self):
        if not self._actualizacion_disponible:
            self._comprobar_actualizaciones(silencioso=False)
            return
        DialogoActualizacion(self, self._actualizacion_disponible).esperar()

    # -----------------------------------------------------------------------
    # Gestión de archivos y asignaturas
    # -----------------------------------------------------------------------
    def _abrir_carpeta_excel(self):
        if os.name == "nt":
            os.startfile(CARPETA_DATOS)
        else:
            DialogoMensaje(
                self, "Carpeta de archivos Excel", f"Ubicación:\n{CARPETA_DATOS}"
            ).esperar()

    def _confirmar_cambios_pendientes(self, accion_texto="continuar"):
        """Devuelve True si se puede continuar, False si el usuario cancela."""
        if not self.cambios_sin_guardar or not self.asignatura_actual:
            return True

        res = DialogoConfirmar(
            self,
            titulo="Cambios sin guardar",
            mensaje=(
                f"Tienes cambios sin guardar en «{self.asignatura_actual}».\n"
                f"¿Quieres guardar antes de {accion_texto}?"
            ),
            texto_confirmar="Guardar",
            texto_secundario="Descartar",
            texto_cancelar="Cancelar",
        ).esperar()

        if res == "confirmar":
            self._guardar_excel(silencioso=True)
            return True
        if res == "secundario":
            self._marcar_sin_guardar(False)
            return True
        return False

    def _al_cerrar(self):
        if self._confirmar_cambios_pendientes("cerrar la aplicación"):
            self.destroy()

    def _obtener_asignaturas_en_disco(self):
        if not os.path.exists(CARPETA_DATOS):
            return []
        return sorted(
            f[:-5]
            for f in os.listdir(CARPETA_DATOS)
            if f.endswith(".xlsx") and not f.startswith("~$")
        )

    def _cargar_lista_asignaturas(self, seleccionar=None):
        archivos = self._obtener_asignaturas_en_disco()
        self._bloqueo_combo = True
        try:
            if archivos:
                self.combo_asignaturas.configure(values=archivos)
                objetivo = seleccionar if seleccionar in archivos else archivos[0]
                self.combo_asignaturas.set(objetivo)
            else:
                self.combo_asignaturas.configure(values=["Sin asignaturas"])
                self.combo_asignaturas.set("Sin asignaturas")
        finally:
            self._bloqueo_combo = False

        if archivos:
            self.btn_duplicar_asignatura.configure(
                state="normal", text_color=PALETTE["btn_sec_text"]
            )
            self.btn_eliminar_asignatura.configure(
                state="normal", text_color=PALETTE["btn_sec_text"]
            )
            self.btn_historial.configure(
                state="normal", text_color=PALETTE["btn_sec_text"]
            )
            objetivo = seleccionar if seleccionar in archivos else archivos[0]
            self._cargar_asignatura(objetivo)
        else:
            self.asignatura_actual = None
            self.evaluaciones = []
            self.alumnos = []
            self._historial_undo = []
            self.btn_duplicar_asignatura.configure(
                state="disabled", text_color=PALETTE["text_muted"]
            )
            self.btn_eliminar_asignatura.configure(
                state="disabled", text_color=PALETTE["text_muted"]
            )
            self.btn_historial.configure(
                state="disabled", text_color=PALETTE["text_muted"]
            )
            self._marcar_sin_guardar(False)
            self.lbl_archivo_activo.configure(text="Sin archivo activo")
            self._actualizar_kpis()
            self._mostrar_estado_vacio(
                "No hay asignaturas todavía",
                "Crea una asignatura nueva o importa un archivo Excel para empezar a calificar.",
            )

    def _al_seleccionar_combo(self, seleccion):
        if self._bloqueo_combo or seleccion == "Sin asignaturas":
            return
        if seleccion == self.asignatura_actual:
            return
        if not self._confirmar_cambios_pendientes("cambiar de asignatura"):
            self._bloqueo_combo = True
            self.combo_asignaturas.set(self.asignatura_actual or "Sin asignaturas")
            self._bloqueo_combo = False
            return
        self._cargar_asignatura(seleccion)

    def _cargar_asignatura(self, nombre):
        self.asignatura_actual = nombre
        ruta = os.path.join(CARPETA_DATOS, f"{nombre}.xlsx")
        try:
            self._leer_desde_excel(ruta)
        except Exception as e:
            DialogoMensaje(
                self, "Error al abrir Excel", f"No se pudo leer «{nombre}.xlsx»:\n{e}", tipo="error"
            ).esperar()
            self.evaluaciones = []
            self.alumnos = []

        self._limpiar_busqueda(renderizar=False)
        self.filtro_estado = "todos"
        self.orden_columna = None
        self.orden_asc = True
        self._historial_undo = []
        self._refrescar_estilos_filtro()
        self._marcar_sin_guardar(False)
        self.lbl_archivo_activo.configure(text=f"Archivo: {nombre}.xlsx")
        self.tabla.reiniciar_posicion()
        self._renderizar_tabla()

    def _nueva_asignatura(self):
        if not self._confirmar_cambios_pendientes("crear una nueva asignatura"):
            return
        existentes = self._obtener_asignaturas_en_disco()
        nombre = DialogoNuevaAsignatura(self, existentes).esperar()
        if not nombre:
            return

        self.asignatura_actual = nombre
        self.evaluaciones = [{"nombre": "Examen 1", "peso": 50.0}]
        self.alumnos = [{"nombre": "Alumno 1", "notas": {"Examen 1": 0.0}}]
        self._guardar_excel(silencioso=True)
        self._cargar_lista_asignaturas(seleccionar=nombre)
        self._mostrar_toast(f"Asignatura «{nombre}» creada", tipo="success")

    def _duplicar_asignatura(self):
        if not self.asignatura_actual:
            self._mostrar_toast("No hay ninguna asignatura seleccionada", tipo="warning")
            return
        if not self._confirmar_cambios_pendientes("duplicar la asignatura"):
            return

        origen = self.asignatura_actual
        existentes = self._obtener_asignaturas_en_disco()
        res = DialogoDuplicarAsignatura(
            self, origen, existentes, len(self.evaluaciones), len(self.alumnos)
        ).esperar()
        if not res:
            return

        nuevo_nombre = res["nombre"]
        modo = res["modo"]
        evals_copia = [{"nombre": e["nombre"], "peso": e["peso"]} for e in self.evaluaciones]

        if modo == "solo_estructura":
            alumnos_copia = []
        elif modo == "alumnos_sin_notas":
            alumnos_copia = [
                {
                    "nombre": a["nombre"],
                    "notas": {e["nombre"]: 0.0 for e in evals_copia},
                }
                for a in self.alumnos
            ]
        else:
            alumnos_copia = [
                {"nombre": a["nombre"], "notas": dict(a["notas"])} for a in self.alumnos
            ]

        self.asignatura_actual = nuevo_nombre
        self.evaluaciones = evals_copia
        self.alumnos = alumnos_copia
        self._guardar_excel(silencioso=True)
        self._cargar_lista_asignaturas(seleccionar=nuevo_nombre)
        self._mostrar_toast(f"Asignatura «{nuevo_nombre}» duplicada", tipo="success")

    def _importar_excel(self):
        if not self._confirmar_cambios_pendientes("importar un archivo Excel"):
            return
        ruta = filedialog.askopenfilename(
            title="Seleccionar archivo Excel",
            filetypes=[("Archivos Excel", "*.xlsx")],
        )
        if not ruta:
            return

        nombre_base = os.path.splitext(os.path.basename(ruta))[0]
        existentes = {e.lower() for e in self._obtener_asignaturas_en_disco()}
        if nombre_base.lower() in existentes:
            res = DialogoConfirmar(
                self,
                titulo="Sobrescribir asignatura",
                mensaje=(
                    f"Ya existe una asignatura llamada «{nombre_base}».\n"
                    "¿Quieres reemplazarla con el archivo importado?\n"
                    "(Se guardará una copia previa en Historial)."
                ),
                texto_confirmar="Reemplazar",
                texto_cancelar="Cancelar",
                peligro=True,
            ).esperar()
            if res != "confirmar":
                return

        try:
            self._leer_desde_excel(ruta)
        except Exception as e:
            DialogoMensaje(
                self, "Error al importar", f"No se pudo leer el archivo Excel:\n{e}", tipo="error"
            ).esperar()
            return

        self.asignatura_actual = nombre_base
        self._guardar_excel(silencioso=True)
        self._cargar_lista_asignaturas(seleccionar=nombre_base)
        self._mostrar_toast(f"«{nombre_base}» importada correctamente", tipo="success")

    def _eliminar_asignatura(self):
        if not self.asignatura_actual:
            self._mostrar_toast("No hay ninguna asignatura seleccionada", tipo="warning")
            return

        nombre = self.asignatura_actual
        res = DialogoConfirmar(
            self,
            titulo="Eliminar asignatura",
            mensaje=(
                f"¿Seguro que quieres eliminar «{nombre}»?\n"
                f"Se borrará permanentemente el archivo «{nombre}.xlsx»."
            ),
            texto_confirmar="Eliminar",
            texto_cancelar="Cancelar",
            peligro=True,
        ).esperar()

        if res != "confirmar":
            return

        ruta = os.path.join(CARPETA_DATOS, f"{nombre}.xlsx")
        try:
            if os.path.exists(ruta):
                os.remove(ruta)
        except PermissionError:
            DialogoMensaje(
                self,
                "Archivo en uso",
                f"No se pudo eliminar «{nombre}.xlsx» porque está abierto en Excel.\n"
                "Ciérralo en Excel e inténtalo de nuevo.",
                tipo="error",
            ).esperar()
            return
        except Exception as e:
            DialogoMensaje(
                self,
                "Error al eliminar",
                f"No se pudo eliminar la asignatura:\n{e}",
                tipo="error",
            ).esperar()
            return

        self.cambios_sin_guardar = False
        self._cargar_lista_asignaturas()
        self._mostrar_toast(f"Asignatura «{nombre}» eliminada", tipo="info")

    # -----------------------------------------------------------------------
    # Lectura y escritura Excel (100% compatible con formato existente)
    # -----------------------------------------------------------------------
    def _leer_desde_excel(self, ruta):
        wb = openpyxl.load_workbook(ruta, data_only=True)
        nuevas_evals = []
        nuevos_alumnos = []
        try:
            ws = wb.active

            if ws.max_row < 1 or ws.max_column < 1:
                self.evaluaciones = []
                self.alumnos = []
                return

            celda_a2 = str(ws.cell(row=2, column=1).value or "").strip().lower()
            tiene_fila_pesos = False
            if ws.max_row >= 2:
                if (
                    "ponderaci" in celda_a2
                    or "peso" in celda_a2
                    or "%" in celda_a2
                    or celda_a2 == ""
                ):
                    tiene_fila_pesos = True
                else:
                    for col in range(2, ws.max_column + 1):
                        v = str(ws.cell(row=2, column=col).value or "")
                        if "%" in v:
                            tiene_fila_pesos = True
                            break

            for col in range(2, ws.max_column + 1):
                titulo = ws.cell(row=1, column=col).value
                if not titulo:
                    continue
                titulo_str = str(titulo).strip()
                if titulo_str.startswith("Media ") or titulo_str.startswith("Aporte "):
                    break

                peso = 0.0
                if tiene_fila_pesos and ws.max_row >= 2:
                    peso_val = ws.cell(row=2, column=col).value
                    try:
                        peso = float(
                            str(peso_val).replace("%", "").replace(",", ".").strip()
                        )
                    except (ValueError, TypeError):
                        peso = 0.0
                nuevas_evals.append({"nombre": titulo_str, "peso": peso})

            fila_inicio_alumnos = 3 if tiene_fila_pesos else 2
            for row in range(fila_inicio_alumnos, ws.max_row + 1):
                nombre_alumno = ws.cell(row=row, column=1).value
                if not nombre_alumno or not str(nombre_alumno).strip():
                    continue
                notas_alumno = {}
                for idx, ev in enumerate(nuevas_evals):
                    val = ws.cell(row=row, column=idx + 2).value
                    try:
                        notas_alumno[ev["nombre"]] = (
                            float(str(val).replace(",", ".")) if val is not None else 0.0
                        )
                    except (ValueError, TypeError):
                        notas_alumno[ev["nombre"]] = 0.0
                nuevos_alumnos.append(
                    {"nombre": str(nombre_alumno).strip(), "notas": notas_alumno}
                )
        finally:
            wb.close()

        self.evaluaciones = nuevas_evals
        self.alumnos = nuevos_alumnos

    def _guardar_excel(self, silencioso=False):
        if not self.asignatura_actual:
            return

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Calificaciones"

        # Estilos limpios y sobrios para Excel
        borde_fino = Side(style="thin", color="CBD5E1")
        borde_header = Side(style="thin", color="1E40AF")
        border_data = Border(
            left=borde_fino, right=borde_fino, top=borde_fino, bottom=borde_fino
        )
        border_hdr = Border(
            left=borde_header, right=borde_header, top=borde_header, bottom=borde_header
        )

        header_fill = PatternFill(start_color="1D4ED8", end_color="1D4ED8", fill_type="solid")
        header_font = Font(name="Segoe UI", size=10, color="FFFFFF", bold=True)

        peso_fill = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")
        peso_font = Font(name="Segoe UI", size=10, color="1E3A8A", bold=True)

        row_even_fill = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
        row_odd_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
        media_fill = PatternFill(start_color="F0FDF4", end_color="F0FDF4", fill_type="solid")
        aporte_fill = PatternFill(start_color="EFF6FF", end_color="EFF6FF", fill_type="solid")

        data_font = Font(name="Segoe UI", size=10, color="0F172A")
        bold_font = Font(name="Segoe UI", size=10, color="0F172A", bold=True)

        ws.row_dimensions[1].height = 28
        ws.row_dimensions[2].height = 22

        # Fila 1 y 2 columna A
        c_a1 = ws.cell(row=1, column=1, value="Alumno")
        c_a1.font = header_font
        c_a1.fill = header_fill
        c_a1.alignment = Alignment(horizontal="left", vertical="center")
        c_a1.border = border_hdr

        c_a2 = ws.cell(row=2, column=1, value="Ponderación (%)")
        c_a2.font = peso_font
        c_a2.fill = peso_fill
        c_a2.alignment = Alignment(horizontal="left", vertical="center")
        c_a2.border = border_data

        for idx, ev in enumerate(self.evaluaciones, start=2):
            c1 = ws.cell(row=1, column=idx, value=ev["nombre"])
            c1.font = header_font
            c1.fill = header_fill
            c1.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c1.border = border_hdr

            c2 = ws.cell(row=2, column=idx, value=ev["peso"])
            c2.font = peso_font
            c2.fill = peso_fill
            c2.alignment = Alignment(horizontal="center", vertical="center")
            c2.number_format = "0.##"
            c2.border = border_data

        col_media = len(self.evaluaciones) + 2
        col_aporte = len(self.evaluaciones) + 3

        for col_idx, titulo in [
            (col_media, "Media Tu Parte (Sobre 10)"),
            (col_aporte, "Aporte al Total"),
        ]:
            c = ws.cell(row=1, column=col_idx, value=titulo)
            c.font = header_font
            c.fill = header_fill
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = border_hdr

            c_p = ws.cell(row=2, column=col_idx, value="")
            c_p.fill = peso_fill
            c_p.border = border_data

        ultima_letra_eval = openpyxl.utils.get_column_letter(len(self.evaluaciones) + 1)

        for r_idx, al in enumerate(self.alumnos, start=3):
            ws.row_dimensions[r_idx].height = 22
            fila_fill = row_odd_fill if (r_idx % 2 == 0) else row_even_fill

            c_nom = ws.cell(row=r_idx, column=1, value=al["nombre"])
            c_nom.font = data_font
            c_nom.fill = fila_fill
            c_nom.alignment = Alignment(horizontal="left", vertical="center")
            c_nom.border = border_data

            for c_idx, ev in enumerate(self.evaluaciones, start=2):
                cell = ws.cell(
                    row=r_idx, column=c_idx, value=al["notas"].get(ev["nombre"], 0.0)
                )
                cell.font = data_font
                cell.fill = fila_fill
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.number_format = "0.##"
                cell.border = border_data

            c_med = ws.cell(row=r_idx, column=col_media)
            c_apo = ws.cell(row=r_idx, column=col_aporte)
            if self.evaluaciones:
                rango_notas = f"B{r_idx}:{ultima_letra_eval}{r_idx}"
                rango_pesos = f"$B$2:${ultima_letra_eval}$2"
                c_med.value = (
                    f"=IF(SUM({rango_pesos})>0, "
                    f"SUMPRODUCT({rango_notas},{rango_pesos})/SUM({rango_pesos}), 0)"
                )
                c_apo.value = f"=SUMPRODUCT({rango_notas},{rango_pesos})/100"
            else:
                c_med.value = 0
                c_apo.value = 0

            c_med.number_format = "0.00"
            c_med.font = bold_font
            c_med.fill = media_fill
            c_med.alignment = Alignment(horizontal="center", vertical="center")
            c_med.border = border_data

            c_apo.number_format = "0.00"
            c_apo.font = bold_font
            c_apo.fill = aporte_fill
            c_apo.alignment = Alignment(horizontal="center", vertical="center")
            c_apo.border = border_data

        # Anchos de columna y congelar cabeceras
        max_nom = max([len(a["nombre"]) for a in self.alumnos] + [18])
        ws.column_dimensions["A"].width = min(max(max_nom + 6, 26), 42)
        for col in range(2, len(self.evaluaciones) + 2):
            letra = openpyxl.utils.get_column_letter(col)
            titulo = self.evaluaciones[col - 2]["nombre"]
            ws.column_dimensions[letra].width = max(len(titulo) + 5, 16)
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_media)].width = 24
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_aporte)].width = 18

        ws.freeze_panes = "B3"
        ws.views.sheetView[0].showGridLines = True

        ruta_salida = os.path.join(CARPETA_DATOS, f"{self.asignatura_actual}.xlsx")
        # Guardar copia automática de la versión anterior antes de sobreescribir
        self._crear_respaldo_archivo(self.asignatura_actual, ruta_salida)
        try:
            wb.save(ruta_salida)
        except PermissionError:
            DialogoMensaje(
                self,
                "Archivo en uso",
                f"No se pudo guardar «{self.asignatura_actual}.xlsx» porque está abierto en Excel.\n"
                "Ciérralo en Excel e inténtalo de nuevo.",
                tipo="error",
            ).esperar()
            return
        except Exception as e:
            DialogoMensaje(
                self, "Error al guardar", f"No se pudo guardar el archivo:\n{e}", tipo="error"
            ).esperar()
            return

        self._marcar_sin_guardar(False)
        if not silencioso:
            self._mostrar_toast(f"Guardado en {self.asignatura_actual}.xlsx", tipo="success")

    # -----------------------------------------------------------------------
    # Acciones sobre alumnos y pruebas
    # -----------------------------------------------------------------------
    def _anadir_alumnos_dialogo(self):
        if not self.asignatura_actual:
            self._mostrar_toast("Crea o importa primero una asignatura", tipo="warning")
            return
        lineas = DialogoAnadirAlumnos(self).esperar()
        if not lineas:
            return
        self._registrar_undo("añadir alumnos")
        for nombre in lineas:
            notas_init = {ev["nombre"]: 0.0 for ev in self.evaluaciones}
            self.alumnos.append({"nombre": nombre, "notas": notas_init})
        self._marcar_sin_guardar(True)
        self._renderizar_tabla()
        txt = "1 alumno añadido" if len(lineas) == 1 else f"{len(lineas)} alumnos añadidos"
        self._mostrar_toast(txt, tipo="info")

    def _eliminar_alumno(self, indice_real):
        if not (0 <= indice_real < len(self.alumnos)):
            return
        nombre = self.alumnos[indice_real]["nombre"]
        res = DialogoConfirmar(
            self,
            titulo="Eliminar alumno",
            mensaje=f"¿Seguro que quieres quitar a «{nombre}» de esta asignatura?",
            texto_confirmar="Eliminar",
            texto_cancelar="Cancelar",
            peligro=True,
        ).esperar()
        if res == "confirmar":
            self._registrar_undo(f"eliminar a {nombre}")
            self.alumnos.pop(indice_real)
            self._marcar_sin_guardar(True)
            self._renderizar_tabla()
            self._mostrar_toast(f"«{nombre}» eliminado", tipo="info")

    def _anadir_evaluacion(self):
        if not self.asignatura_actual:
            self._mostrar_toast("Crea o importa primero una asignatura", tipo="warning")
            return
        nueva = DialogoNuevaPrueba(self, self.evaluaciones).esperar()
        if not nueva:
            return
        self._registrar_undo(f"añadir prueba «{nueva['nombre']}»")
        self.evaluaciones.append(nueva)
        for al in self.alumnos:
            al["notas"][nueva["nombre"]] = 0.0
        self._marcar_sin_guardar(True)
        self._renderizar_tabla()
        self._mostrar_toast(f"Prueba «{nueva['nombre']}» añadida", tipo="info")

    def _editar_evaluaciones_dialogo(self):
        if not self.asignatura_actual:
            self._mostrar_toast("Crea o importa primero una asignatura", tipo="warning")
            return
        if not self.evaluaciones:
            self._mostrar_toast("Aún no hay pruebas creadas", tipo="warning")
            return
        resultado = DialogoEditarPruebas(self, self.evaluaciones).esperar()
        if resultado is None:
            return
        self._registrar_undo("editar pruebas y pesos")
        nuevas_evals, mapeo_nombres = resultado
        for al in self.alumnos:
            nuevas_notas = {}
            for orig_nom, nuevo_nom in mapeo_nombres.items():
                nuevas_notas[nuevo_nom] = al["notas"].get(orig_nom, 0.0)
            al["notas"] = nuevas_notas
        self.evaluaciones = nuevas_evals
        self._marcar_sin_guardar(True)
        self._renderizar_tabla()
        self._mostrar_toast("Pruebas y pesos actualizados", tipo="info")

    # -----------------------------------------------------------------------
    # Búsqueda instantánea
    # -----------------------------------------------------------------------
    def _al_cambiar_busqueda(self, _event=None):
        texto = self.entry_buscar.get()
        if texto:
            if not self.btn_limpiar_busqueda.winfo_ismapped():
                self.btn_limpiar_busqueda.pack(side="right", padx=(0, 6), pady=3)
        else:
            if self.btn_limpiar_busqueda.winfo_ismapped():
                self.btn_limpiar_busqueda.pack_forget()
        if texto != self._texto_busqueda:
            self._texto_busqueda = texto
            if self.asignatura_actual:
                self._renderizar_tabla()

    def _limpiar_busqueda(self, renderizar=True):
        if self.entry_buscar.get():
            self.entry_buscar.delete(0, "end")
        if self.btn_limpiar_busqueda.winfo_ismapped():
            self.btn_limpiar_busqueda.pack_forget()
        try:
            if self.focus_get() != self.entry_buscar._entry:
                self.entry_buscar._activate_placeholder()
        except Exception:
            pass
        cambio = self._texto_busqueda != ""
        self._texto_busqueda = ""
        if renderizar and cambio and self.asignatura_actual:
            self._renderizar_tabla()

    def _establecer_filtro_estado(self, estado):
        if self.filtro_estado == estado:
            return
        self.filtro_estado = estado
        self._refrescar_estilos_filtro()
        if self.asignatura_actual:
            self._renderizar_tabla()

    def _refrescar_estilos_filtro(self):
        activos = {
            "todos": (PALETTE["primary_soft"], PALETTE["primary_text"]),
            "aprobados": (PALETTE["success_bg"], PALETTE["success_text"]),
            "suspensos": (PALETTE["danger_bg"], PALETTE["danger_text"]),
        }
        for clave, btn in self._botones_filtro.items():
            if clave == self.filtro_estado:
                bg, fg = activos[clave]
                btn.configure(fg_color=bg, text_color=fg, font=font(12, "bold"))
            else:
                btn.configure(
                    fg_color="transparent",
                    text_color=PALETTE["text_secondary"],
                    font=font(12),
                )

    def _limpiar_todos_filtros(self):
        self._limpiar_busqueda(renderizar=False)
        self.filtro_estado = "todos"
        self._refrescar_estilos_filtro()
        if self.asignatura_actual:
            self._renderizar_tabla()

    def _alternar_orden(self, columna):
        if self.orden_columna != columna:
            self.orden_columna = columna
            # Alfabético empieza A→Z; numérico empieza mayor→menor
            self.orden_asc = True if columna == "nombre" else False
        else:
            por_defecto_asc = True if columna == "nombre" else False
            if self.orden_asc == por_defecto_asc:
                self.orden_asc = not self.orden_asc
            else:
                # Tercer clic vuelve al orden original
                self.orden_columna = None
                self.orden_asc = True
        if self.asignatura_actual:
            self._renderizar_tabla()

    def _sufijo_orden(self, columna):
        if self.orden_columna != columna:
            return ""
        return " ▲" if self.orden_asc else " ▼"

    # -----------------------------------------------------------------------
    # Cálculos y KPIs
    # -----------------------------------------------------------------------
    def _calcular_resultados_alumno(self, notas_dict):
        suma_ponderada = 0.0
        peso_total = sum(e["peso"] for e in self.evaluaciones)
        for ev in self.evaluaciones:
            nota = notas_dict.get(ev["nombre"], 0.0)
            suma_ponderada += nota * (ev["peso"] / 100.0)
        aporte_total = suma_ponderada
        media_parte = (suma_ponderada / (peso_total / 100.0)) if peso_total > 0 else 0.0
        return round(media_parte, 2), round(aporte_total, 2)

    def _actualizar_kpis(self, mostrados=None):
        total = len(self.alumnos)
        n_pruebas = len(self.evaluaciones)
        peso_total = sum(e["peso"] for e in self.evaluaciones)

        # KPI 1: Alumnos
        self.kpi_alumnos_val.configure(text=str(total))
        txt_pruebas = "1 prueba" if n_pruebas == 1 else f"{n_pruebas} pruebas"
        if mostrados is not None and mostrados != total:
            self.kpi_alumnos_sub.configure(text=f"Mostrando {mostrados} de {total} · {txt_pruebas}")
        else:
            self.kpi_alumnos_sub.configure(text=f"{txt_pruebas} configuradas")

        # KPI 2 y 3: Media y Aprobados
        if total == 0:
            self.kpi_media_val.configure(text="—", text_color=PALETTE["text_muted"])
            self.kpi_aprobados_val.configure(text="0")
            self.kpi_aprobados_pct.configure(
                text="0%", fg_color=PALETTE["chip_bg"], text_color=PALETTE["chip_text"]
            )
            self.kpi_barra_aprobados.set(0.0)
            self.kpi_barra_aprobados.configure(progress_color=PALETTE["success_bar"])
            self.kpi_aprobados_sub.configure(text="Sin alumnos")
        else:
            medias = [self._calcular_resultados_alumno(a["notas"])[0] for a in self.alumnos]
            media_clase = sum(medias) / total
            aprobados = sum(1 for m in medias if m >= 5.0)
            suspensos = total - aprobados
            pct = (aprobados / total) * 100.0

            color_media = PALETTE["success_text"] if media_clase >= 5.0 else PALETTE["danger_text"]
            self.kpi_media_val.configure(text=f"{media_clase:.2f}", text_color=color_media)

            self.kpi_aprobados_val.configure(text=f"{aprobados}/{total}")
            if pct >= 50.0:
                p_bg, p_fg = PALETTE["success_bg"], PALETTE["success_text"]
                bar_col = PALETTE["success_bar"]
            else:
                p_bg, p_fg = PALETTE["danger_bg"], PALETTE["danger_text"]
                bar_col = PALETTE["danger_text"]
            self.kpi_aprobados_pct.configure(text=f"{pct:.0f}%", fg_color=p_bg, text_color=p_fg)
            self.kpi_barra_aprobados.set(max(0.0, min(1.0, pct / 100.0)))
            self.kpi_barra_aprobados.configure(progress_color=bar_col)
            txt_susp = "1 suspenso" if suspensos == 1 else f"{suspensos} suspensos"
            self.kpi_aprobados_sub.configure(text=txt_susp)

        # KPI 4: Peso configurado
        self.kpi_peso_val.configure(text=f"{formatear_numero(peso_total)}%")
        if abs(peso_total - 100.0) < 0.01:
            estado, bg, fg = "Completa", PALETTE["success_bg"], PALETTE["success_text"]
        elif peso_total < 100.0:
            estado, bg, fg = "Parcial", PALETTE["warning_bg"], PALETTE["warning_text"]
        else:
            estado, bg, fg = "Excede", PALETTE["danger_bg"], PALETTE["danger_text"]
        self.kpi_peso_badge.configure(text=estado, fg_color=bg, text_color=fg)
        self.kpi_peso_sub.configure(text=f"Máx. {peso_total / 10.0:.1f} pts al total")

    # -----------------------------------------------------------------------
    # Renderizado de la tabla moderna
    # -----------------------------------------------------------------------
    def _mostrar_estado_vacio(self, titulo, subtitulo, boton_texto=None, boton_cmd=None):
        for w in self.tabla.inner.winfo_children():
            w.destroy()
        self.celdas_matriz = []
        self.tabla.inner.grid_columnconfigure(0, weight=1)

        cont = ctk.CTkFrame(self.tabla.inner, fg_color="transparent")
        cont.pack(expand=True, pady=72, padx=24)

        ctk.CTkLabel(
            cont, text=titulo, font=font(16, "bold"), text_color=PALETTE["text"]
        ).pack()
        ctk.CTkLabel(
            cont,
            text=subtitulo,
            font=font(13),
            text_color=PALETTE["text_muted"],
            justify="center",
        ).pack(pady=(6, 14))

        if boton_texto and boton_cmd:
            self._crear_boton_secundario(cont, boton_texto, boton_cmd, width=160).pack()

        self.tabla.actualizar_scroll()

    def _configurar_columnas_fila(self, frame_fila, anchos_eval):
        frame_fila.grid_columnconfigure(0, minsize=230, weight=1)
        for i, w in enumerate(anchos_eval, start=1):
            frame_fila.grid_columnconfigure(i, minsize=w, weight=0)
        c_med = len(anchos_eval) + 1
        frame_fila.grid_columnconfigure(c_med, minsize=136, weight=0)
        frame_fila.grid_columnconfigure(c_med + 1, minsize=124, weight=0)
        frame_fila.grid_columnconfigure(c_med + 2, minsize=46, weight=0)

    def _renderizar_tabla(self):
        for w in self.tabla.inner.winfo_children():
            w.destroy()
        self.celdas_matriz = []

        if not self.asignatura_actual:
            self._actualizar_kpis()
            self._mostrar_estado_vacio(
                "No hay asignaturas todavía",
                "Crea una asignatura nueva o importa un archivo Excel para comenzar.",
            )
            return

        filtro = normalizar_texto(self._texto_busqueda.strip())
        filtrados = []
        for idx_real, al in enumerate(self.alumnos):
            if filtro and filtro not in normalizar_texto(al["nombre"]):
                continue
            media_al, aporte_al = self._calcular_resultados_alumno(al["notas"])
            if self.filtro_estado == "aprobados" and media_al < 5.0:
                continue
            if self.filtro_estado == "suspensos" and media_al >= 5.0:
                continue
            filtrados.append((idx_real, al, media_al, aporte_al))

        # Ordenación de vista (sin alterar el orden base de self.alumnos)
        if self.orden_columna == "nombre":
            filtrados.sort(
                key=lambda item: normalizar_texto(item[1]["nombre"]),
                reverse=not self.orden_asc,
            )
        elif self.orden_columna == "media":
            filtrados.sort(key=lambda item: item[2], reverse=not self.orden_asc)
        elif self.orden_columna == "aporte":
            filtrados.sort(key=lambda item: item[3], reverse=not self.orden_asc)
        elif isinstance(self.orden_columna, tuple) and self.orden_columna[0] == "eval":
            ev_nom_ord = self.orden_columna[1]
            filtrados.sort(
                key=lambda item: item[1]["notas"].get(ev_nom_ord, 0.0),
                reverse=not self.orden_asc,
            )

        self._actualizar_kpis(mostrados=len(filtrados))

        if not self.alumnos:
            self._mostrar_estado_vacio(
                "Esta asignatura aún no tiene alumnos",
                "Pulsa «+ Añadir alumnos» para pegar tu lista de clase.",
                boton_texto="+ Añadir alumnos",
                boton_cmd=self._anadir_alumnos_dialogo,
            )
            return

        if not filtrados:
            if self.filtro_estado == "suspensos" and not filtro:
                titulo_v, sub_v = (
                    "Sin alumnos suspensos",
                    "Todos los alumnos tienen una media igual o superior a 5.00.",
                )
            elif self.filtro_estado == "aprobados" and not filtro:
                titulo_v, sub_v = (
                    "Sin alumnos aprobados",
                    "Todavía no hay alumnos con una media igual o superior a 5.00.",
                )
            else:
                titulo_v = "Sin coincidencias"
                sub_v = "Ningún alumno coincide con los filtros actuales."
            self._mostrar_estado_vacio(
                titulo_v,
                sub_v,
                boton_texto="Ver todos",
                boton_cmd=self._limpiar_todos_filtros,
            )
            return

        # Calcular anchos fijos coherentes por prueba
        anchos_eval = [
            max(114, min(168, len(ev["nombre"]) * 8 + 26)) for ev in self.evaluaciones
        ]
        peso_total = sum(e["peso"] for e in self.evaluaciones)
        col_media = len(self.evaluaciones) + 1
        col_aporte = len(self.evaluaciones) + 2
        col_borrar = len(self.evaluaciones) + 3

        # --- CABECERA DIFERENCIADA (con ordenación al hacer clic) ---
        hdr_row = ctk.CTkFrame(
            self.tabla.inner, fg_color=PALETTE["header_table"], corner_radius=0
        )
        hdr_row.pack(fill="x")
        self._configurar_columnas_fila(hdr_row, anchos_eval)

        lbl_h_nom = ctk.CTkLabel(
            hdr_row,
            text=f"ALUMNO{self._sufijo_orden('nombre')}",
            font=font(11, "bold"),
            text_color=(
                PALETTE["primary_text"]
                if self.orden_columna == "nombre"
                else PALETTE["text_secondary"]
            ),
            anchor="w",
            cursor="hand2",
        )
        lbl_h_nom.grid(row=0, column=0, padx=(18, 8), pady=12, sticky="ew")
        lbl_h_nom.bind("<Button-1>", lambda _e: self._alternar_orden("nombre"))

        for idx, ev in enumerate(self.evaluaciones, start=1):
            col_key = ("eval", ev["nombre"])
            activa_ord = self.orden_columna == col_key
            celda_h = ctk.CTkFrame(
                hdr_row, fg_color="transparent", width=anchos_eval[idx - 1], cursor="hand2"
            )
            celda_h.grid(row=0, column=idx, padx=4, pady=8, sticky="n")

            lbl_ev = ctk.CTkLabel(
                celda_h,
                text=f"{ev['nombre']}{self._sufijo_orden(col_key)}",
                font=font(12, "bold"),
                text_color=PALETTE["primary_text"] if activa_ord else PALETTE["text"],
                wraplength=anchos_eval[idx - 1] - 12,
                justify="center",
                cursor="hand2",
            )
            lbl_ev.pack()

            lbl_pct = ctk.CTkLabel(
                celda_h,
                text=f"{formatear_numero(ev['peso'])}%",
                font=font(10, "bold"),
                fg_color=PALETTE["primary_soft"],
                text_color=PALETTE["primary_text"],
                corner_radius=6,
                padx=7,
                pady=1,
                cursor="hand2",
            )
            lbl_pct.pack(pady=(3, 0))

            for w_h in (celda_h, lbl_ev, lbl_pct):
                w_h.bind("<Button-1>", lambda _e, ck=col_key: self._alternar_orden(ck))

        # Cabecera Media Tu Parte (ordenable)
        h_med = ctk.CTkFrame(hdr_row, fg_color="transparent", cursor="hand2")
        h_med.grid(row=0, column=col_media, padx=6, pady=8)
        lbl_hm1 = ctk.CTkLabel(
            h_med,
            text=f"Media Tu Parte{self._sufijo_orden('media')}",
            font=font(12, "bold"),
            text_color=(
                PALETTE["primary_text"] if self.orden_columna == "media" else PALETTE["text"]
            ),
            cursor="hand2",
        )
        lbl_hm1.pack()
        lbl_hm2 = ctk.CTkLabel(
            h_med, text="Sobre 10", font=font(10), text_color=PALETTE["text_muted"], cursor="hand2"
        )
        lbl_hm2.pack()
        for w_h in (h_med, lbl_hm1, lbl_hm2):
            w_h.bind("<Button-1>", lambda _e: self._alternar_orden("media"))

        # Cabecera Aporte Total (ordenable)
        h_apo = ctk.CTkFrame(hdr_row, fg_color="transparent", cursor="hand2")
        h_apo.grid(row=0, column=col_aporte, padx=6, pady=8)
        lbl_ha1 = ctk.CTkLabel(
            h_apo,
            text=f"Aporte Total{self._sufijo_orden('aporte')}",
            font=font(12, "bold"),
            text_color=(
                PALETTE["primary_text"] if self.orden_columna == "aporte" else PALETTE["text"]
            ),
            cursor="hand2",
        )
        lbl_ha1.pack()
        lbl_ha2 = ctk.CTkLabel(
            h_apo,
            text=f"Sobre {peso_total / 10.0:.1f} pts",
            font=font(10),
            text_color=PALETTE["text_muted"],
            cursor="hand2",
        )
        lbl_ha2.pack()
        for w_h in (h_apo, lbl_ha1, lbl_ha2):
            w_h.bind("<Button-1>", lambda _e: self._alternar_orden("aporte"))

        ctk.CTkFrame(self.tabla.inner, height=1, fg_color=PALETTE["border"]).pack(fill="x")

        # --- FILAS DE ALUMNOS ---
        teclas_ignorar = {
            "Return", "KP_Enter", "Up", "Down", "Left", "Right",
            "Tab", "ISO_Left_Tab", "Shift_L", "Shift_R",
            "Control_L", "Control_R", "Alt_L", "Alt_R", "Escape",
        }

        for vis_idx, (real_idx, al, _m_init, _a_init) in enumerate(filtrados):
            row_bg = PALETTE["row_alt"] if vis_idx % 2 == 1 else PALETTE["card"]
            fila = ctk.CTkFrame(self.tabla.inner, fg_color=row_bg, corner_radius=0)
            fila.pack(fill="x")
            self._configurar_columnas_fila(fila, anchos_eval)

            # Celda nombre (doble clic para renombrar en línea)
            celda_nom = ctk.CTkFrame(fila, fg_color="transparent")
            celda_nom.grid(row=0, column=0, padx=(18, 8), pady=8, sticky="ew")

            lbl_nom = ctk.CTkLabel(
                celda_nom,
                text=al["nombre"],
                font=font(13),
                text_color=PALETTE["text"],
                anchor="w",
                cursor="hand2",
            )
            lbl_nom.pack(fill="x")
            lbl_nom.bind(
                "<Double-Button-1>",
                lambda _e, alumno=al, lbl=lbl_nom, cont=celda_nom: self._iniciar_renombrado_inline(
                    alumno, lbl, cont
                ),
            )

            # Pills de resultados (Media y Aporte)
            pill_media = ctk.CTkLabel(
                fila,
                text="0.00",
                width=74,
                height=28,
                corner_radius=7,
                font=font(13, "bold"),
            )
            pill_media.grid(row=0, column=col_media, padx=8, pady=7)

            pill_aporte = ctk.CTkLabel(
                fila,
                text="0.00",
                width=74,
                height=28,
                corner_radius=7,
                font=font(13, "bold"),
                fg_color=PALETTE["primary_soft"],
                text_color=PALETTE["primary_text"],
            )
            pill_aporte.grid(row=0, column=col_aporte, padx=8, pady=7)

            def actualizar_fila(alumno=al, pm=pill_media, pa=pill_aporte):
                m, a = self._calcular_resultados_alumno(alumno["notas"])
                if m >= 5.0:
                    pm.configure(
                        text=f"{m:.2f}",
                        fg_color=PALETTE["success_bg"],
                        text_color=PALETTE["success_text"],
                    )
                else:
                    pm.configure(
                        text=f"{m:.2f}",
                        fg_color=PALETTE["danger_bg"],
                        text_color=PALETTE["danger_text"],
                    )
                pa.configure(text=f"{a:.2f}")
                self._actualizar_kpis(mostrados=len(filtrados))

            # Campos de nota centrados con resalte azul al enfocar
            fila_entries = []
            for col_i, ev in enumerate(self.evaluaciones):
                ent = ctk.CTkEntry(
                    fila,
                    width=82,
                    height=30,
                    corner_radius=7,
                    border_width=1,
                    fg_color=PALETTE["input_bg"],
                    border_color=PALETTE["input_border"],
                    text_color=PALETTE["text"],
                    font=font(13),
                    justify="center",
                )
                nota_inicial = al["notas"].get(ev["nombre"], 0.0)
                ent.insert(0, formatear_numero(nota_inicial))
                ent.grid(row=0, column=col_i + 1, padx=6, pady=7)

                sesion_edicion = {"estado": None, "registrado": False}

                def on_focus_in(_e, widget=ent, ses=sesion_edicion):
                    widget.configure(border_color=PALETTE["input_focus"], border_width=2)
                    ses["estado"] = self._capturar_estado()
                    ses["registrado"] = False

                def on_focus_out(_e, widget=ent, alumno=al, ev_nom=ev["nombre"], ses=sesion_edicion):
                    txt = widget.get().replace(",", ".").strip()
                    try:
                        val = float(txt) if txt != "" else 0.0
                        widget.configure(border_color=PALETTE["input_border"], border_width=1)
                        # Mantener limpio si estaba vacío
                        if txt == "":
                            widget.delete(0, "end")
                            widget.insert(0, "0")
                            if alumno["notas"].get(ev_nom, 0.0) != 0.0:
                                if not ses["registrado"]:
                                    self._registrar_undo(f"nota en {ev_nom}", ses["estado"])
                                    ses["registrado"] = True
                                alumno["notas"][ev_nom] = 0.0
                                self._marcar_sin_guardar(True)
                    except ValueError:
                        widget.configure(border_color=PALETTE["danger_text"], border_width=2)

                def on_key_release(
                    event,
                    widget=ent,
                    alumno=al,
                    ev_nom=ev["nombre"],
                    cb=actualizar_fila,
                    ses=sesion_edicion,
                ):
                    if event.keysym in teclas_ignorar:
                        return
                    txt = widget.get().replace(",", ".").strip()
                    invalido = False
                    if txt == "":
                        val = 0.0
                    else:
                        try:
                            val = float(txt)
                        except ValueError:
                            val = 0.0
                            invalido = True

                    if invalido:
                        widget.configure(border_color=PALETTE["danger_text"], border_width=2)
                    else:
                        widget.configure(border_color=PALETTE["input_focus"], border_width=2)

                    anterior = alumno["notas"].get(ev_nom, 0.0)
                    if abs(val - anterior) > 1e-9:
                        if not ses["registrado"]:
                            self._registrar_undo(f"nota en {ev_nom}", ses["estado"])
                            ses["registrado"] = True
                        alumno["notas"][ev_nom] = val
                        self._marcar_sin_guardar(True)
                        cb()

                ent.bind("<FocusIn>", on_focus_in)
                ent.bind("<FocusOut>", on_focus_out)
                ent.bind("<KeyRelease>", on_key_release)
                ent.bind(
                    "<Return>",
                    lambda _e, r=vis_idx, c=col_i: self._navegar_celda(r + 1, c),
                )
                ent.bind(
                    "<KP_Enter>",
                    lambda _e, r=vis_idx, c=col_i: self._navegar_celda(r + 1, c),
                )
                ent.bind(
                    "<Down>",
                    lambda _e, r=vis_idx, c=col_i: self._navegar_celda(r + 1, c),
                )
                ent.bind(
                    "<Up>",
                    lambda _e, r=vis_idx, c=col_i: self._navegar_celda(r - 1, c),
                )

                fila_entries.append(ent)

            self.celdas_matriz.append(fila_entries)

            # Botón discreto para eliminar alumno
            btn_del = ctk.CTkButton(
                fila,
                text="✕",
                width=28,
                height=28,
                corner_radius=7,
                font=font(12),
                fg_color="transparent",
                text_color=PALETTE["text_muted"],
                hover_color=PALETTE["danger_hover"],
                command=lambda idx=real_idx: self._eliminar_alumno(idx),
            )
            btn_del.grid(row=0, column=col_borrar, padx=(2, 12), pady=7)
            btn_del.bind(
                "<Enter>", lambda _e, b=btn_del: b.configure(text_color=PALETTE["danger_text"])
            )
            btn_del.bind(
                "<Leave>", lambda _e, b=btn_del: b.configure(text_color=PALETTE["text_muted"])
            )

            actualizar_fila()

            if vis_idx < len(filtrados) - 1:
                ctk.CTkFrame(
                    self.tabla.inner, height=1, fg_color=PALETTE["divider"]
                ).pack(fill="x")

        self.tabla.actualizar_scroll()

    def _navegar_celda(self, fila_destino, col_destino):
        if 0 <= fila_destino < len(self.celdas_matriz):
            fila = self.celdas_matriz[fila_destino]
            if 0 <= col_destino < len(fila):
                objetivo = fila[col_destino]
                objetivo.focus_set()
                objetivo.select_range(0, "end")
                objetivo.icursor("end")
                self.tabla.asegurar_visible(objetivo)
        return "break"

    def _iniciar_renombrado_inline(self, alumno, lbl_nom, contenedor):
        if getattr(contenedor, "_editando", False):
            return
        contenedor._editando = True
        lbl_nom.pack_forget()

        ent = ctk.CTkEntry(
            contenedor,
            height=30,
            corner_radius=7,
            border_width=2,
            fg_color=PALETTE["input_bg"],
            border_color=PALETTE["input_focus"],
            text_color=PALETTE["text"],
            font=font(13),
        )
        ent.insert(0, alumno["nombre"])
        ent.pack(fill="x")
        ent.focus_set()
        ent.select_range(0, "end")
        self._entry_renombrando = ent

        finalizado = {"done": False}

        def cerrar_edicion(guardar):
            if finalizado["done"]:
                return
            finalizado["done"] = True
            contenedor._editando = False
            if self._entry_renombrando is ent:
                self._entry_renombrando = None
            if not ent.winfo_exists():
                return
            nuevo = ent.get().strip()
            ent.destroy()
            if guardar and nuevo and nuevo != alumno["nombre"]:
                self._registrar_undo(f"renombrar a {alumno['nombre']}")
                alumno["nombre"] = nuevo
                if lbl_nom.winfo_exists():
                    lbl_nom.configure(text=nuevo)
                self._marcar_sin_guardar(True)
                self._mostrar_toast("Nombre de alumno actualizado", tipo="info")
            if lbl_nom.winfo_exists():
                lbl_nom.pack(fill="x")

        ent.bind("<Return>", lambda _e: cerrar_edicion(True))
        ent.bind("<KP_Enter>", lambda _e: cerrar_edicion(True))
        ent.bind("<Escape>", lambda _e: cerrar_edicion(False))
        ent.bind("<FocusOut>", lambda _e: cerrar_edicion(True))


if __name__ == "__main__":
    app = GestorNotasApp()
    app.mainloop()
