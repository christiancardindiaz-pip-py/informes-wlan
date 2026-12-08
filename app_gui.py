from pathlib import Path
import ctypes
import os
import subprocess
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from Mensual.generar_informe_mensual import (
    JSON_DESCRIPCIONES_DEFECTO as JSON_MENSUAL_DEFECTO,
    PLANTILLA_MENSUAL_DEFECTO,
    WORD_SALIDA_DEFECTO as SALIDA_MENSUAL_DEFECTO,
    generar_informe_mensual as ejecutar_mensual,
)
from Semanal.generar_informe_semanal import (
    ARCHIVO_DESCRIPCIONES_DEFECTO as JSON_SEMANAL_DEFECTO,
    PLANTILLA_WORD_DEFECTO as PLANTILLA_SEMANAL_DEFECTO,
    WORD_RESULTADO_DEFECTO as SALIDA_SEMANAL_DEFECTO,
    generar_informe as ejecutar_semanal,
)


# ==========================================================
# PALETA Y ESTILO MINIMALISTA INSPIRADO EN APPLE
# ==========================================================

BG_WINDOW = "#F5F5F7"
BG_CARD = "#FFFFFF"
BG_INPUT = "#F9F9FB"
BORDER_LIGHT = "#E5E5EA"
TEXT_MAIN = "#1D1D1F"
TEXT_MUTED = "#6E6E73"
BLUE_APPLE = "#007AFF"
BLUE_APPLE_HOVER = "#0062CC"
SOFT_BLUE_BG = "#EAF3FF"

FONT_FAMILY = "Segoe UI"


def activar_dpi_windows() -> None:
    """Mejora la nitidez tipográfica en pantallas con escalado DPI en Windows 11."""
    if os.name == "nt":
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass


class InformesWLANApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Informes WLAN")
        self.geometry("720x660")
        self.minsize(640, 580)
        self.configure(bg=BG_WINDOW)

        self.modo_var = tk.StringVar(value="semanal")
        self.archivos_excel: list[str] = []
        self.salida_var = tk.StringVar(value=str(SALIDA_SEMANAL_DEFECTO))
        self.plantilla_var = tk.StringVar(value=str(PLANTILLA_SEMANAL_DEFECTO))
        self.json_var = tk.StringVar(value=str(JSON_SEMANAL_DEFECTO))
        self.abrir_word_var = tk.BooleanVar(value=True)
        self.avanzado_abierto = False
        self.procesando = False

        self._configurar_estilos()
        self._construir_interfaz()
        self._cambiar_modo()

    def _configurar_estilos(self) -> None:
        estilo = ttk.Style(self)
        estilo.theme_use("clam")

        estilo.configure("App.TFrame", background=BG_WINDOW)
        estilo.configure("Card.TFrame", background=BG_CARD)

        estilo.configure(
            "Titulo.TLabel",
            background=BG_WINDOW,
            foreground=TEXT_MAIN,
            font=(FONT_FAMILY, 20, "bold"),
        )
        estilo.configure(
            "Subtitulo.TLabel",
            background=BG_WINDOW,
            foreground=TEXT_MUTED,
            font=(FONT_FAMILY, 10),
        )
        estilo.configure(
            "Seccion.TLabel",
            background=BG_CARD,
            foreground=TEXT_MAIN,
            font=(FONT_FAMILY, 11, "bold"),
        )
        estilo.configure(
            "Ayuda.TLabel",
            background=BG_CARD,
            foreground=TEXT_MUTED,
            font=(FONT_FAMILY, 9),
        )
        estilo.configure(
            "Ruta.TEntry",
            fieldbackground=BG_INPUT,
            foreground=TEXT_MAIN,
            bordercolor=BORDER_LIGHT,
            lightcolor=BORDER_LIGHT,
            darkcolor=BORDER_LIGHT,
            padding=7,
            font=(FONT_FAMILY, 9),
        )
        estilo.configure(
            "Secundario.TButton",
            background="#EFEFF4",
            foreground=TEXT_MAIN,
            bordercolor=BORDER_LIGHT,
            font=(FONT_FAMILY, 9, "bold"),
            padding=(12, 6),
        )
        estilo.map(
            "Secundario.TButton",
            background=[("active", "#E5E5EA")],
        )
        estilo.configure(
            "Primario.TButton",
            background=BLUE_APPLE,
            foreground="#FFFFFF",
            bordercolor=BLUE_APPLE,
            font=(FONT_FAMILY, 10, "bold"),
            padding=(20, 9),
        )
        estilo.map(
            "Primario.TButton",
            background=[("active", BLUE_APPLE_HOVER), ("disabled", "#9EC9FF")],
        )

    def _crear_tarjeta(self, padre: tk.Widget) -> tk.Frame:
        return tk.Frame(
            padre,
            bg=BG_CARD,
            highlightbackground=BORDER_LIGHT,
            highlightthickness=1,
            padx=18,
            pady=14,
        )

    def _construir_interfaz(self) -> None:
        raiz = ttk.Frame(self, style="App.TFrame", padding=24)
        raiz.pack(fill="both", expand=True)

        # Encabezado limpio estilo Apple
        ttk.Label(raiz, text="Informes WLAN", style="Titulo.TLabel").pack(anchor="w")
        ttk.Label(
            raiz,
            text="Automatización de reportes semanales y mensuales en Word",
            style="Subtitulo.TLabel",
        ).pack(anchor="w", pady=(2, 16))

        # Tarjeta 1: Selección de modo (Semanal / Mensual)
        tarjeta_modo = self._crear_tarjeta(raiz)
        tarjeta_modo.pack(fill="x", pady=(0, 12))

        ttk.Label(tarjeta_modo, text="Modalidad del informe", style="Seccion.TLabel").pack(
            anchor="w"
        )

        fila_modo = tk.Frame(tarjeta_modo, bg=BG_CARD)
        fila_modo.pack(anchor="w", pady=(8, 0))

        for etiqueta, valor in (
            ("Informe Semanal (1 Excel)", "semanal"),
            ("Informe Mensual (Varios Excel)", "mensual"),
        ):
            tk.Radiobutton(
                fila_modo,
                text=etiqueta,
                variable=self.modo_var,
                value=valor,
                command=self._cambiar_modo,
                bg=BG_CARD,
                fg=TEXT_MAIN,
                activebackground=BG_CARD,
                activeforeground=BLUE_APPLE,
                selectcolor=SOFT_BLUE_BG,
                font=(FONT_FAMILY, 10),
                cursor="hand2",
            ).pack(side="left", padx=(0, 28))

        # Tarjeta 2: Carga de archivos Excel según elección
        tarjeta_excel = self._crear_tarjeta(raiz)
        tarjeta_excel.pack(fill="x", pady=(0, 12))

        cab_excel = tk.Frame(tarjeta_excel, bg=BG_CARD)
        cab_excel.pack(fill="x")

        self.lbl_titulo_excel = ttk.Label(
            cab_excel, text="Archivo Excel de entrada", style="Seccion.TLabel"
        )
        self.lbl_titulo_excel.pack(side="left")

        ttk.Button(
            cab_excel,
            text="Limpiar",
            style="Secundario.TButton",
            command=self._limpiar_archivos,
        ).pack(side="right", padx=(6, 0))

        self.btn_cargar_excel = ttk.Button(
            cab_excel,
            text="Seleccionar Excel...",
            style="Secundario.TButton",
            command=self._seleccionar_excel,
        )
        self.btn_cargar_excel.pack(side="right")

        self.lbl_ayuda_excel = ttk.Label(
            tarjeta_excel,
            text="",
            style="Ayuda.TLabel",
        )
        self.lbl_ayuda_excel.pack(anchor="w", pady=(4, 8))

        self.listbox_excel = tk.Listbox(
            tarjeta_excel,
            height=3,
            bg=BG_INPUT,
            fg=TEXT_MAIN,
            selectbackground=SOFT_BLUE_BG,
            selectforeground=TEXT_MAIN,
            relief="flat",
            highlightthickness=1,
            highlightbackground=BORDER_LIGHT,
            font=(FONT_FAMILY, 9),
        )
        self.listbox_excel.pack(fill="x")

        # Tarjeta 3: Destino del Word resultante
        tarjeta_salida = self._crear_tarjeta(raiz)
        tarjeta_salida.pack(fill="x", pady=(0, 12))

        ttk.Label(
            tarjeta_salida, text="Guardar Word resultante en", style="Seccion.TLabel"
        ).pack(anchor="w", pady=(0, 8))

        fila_salida = tk.Frame(tarjeta_salida, bg=BG_CARD)
        fila_salida.pack(fill="x")

        ttk.Entry(
            fila_salida, textvariable=self.salida_var, style="Ruta.TEntry"
        ).pack(side="left", fill="x", expand=True, padx=(0, 8))

        ttk.Button(
            fila_salida,
            text="Guardar como...",
            style="Secundario.TButton",
            command=self._elegir_guardado_word,
        ).pack(side="right")

        # Sección colapsable de plantilla y JSON
        self.lbl_toggle_avanzado = tk.Label(
            raiz,
            text="▸ Rutas de plantilla y JSON (opcional)",
            bg=BG_WINDOW,
            fg=BLUE_APPLE,
            font=(FONT_FAMILY, 9, "bold"),
            cursor="hand2",
        )
        self.lbl_toggle_avanzado.pack(anchor="w", pady=(0, 6))
        self.lbl_toggle_avanzado.bind("<Button-1>", lambda _e: self._toggle_avanzado())

        self.tarjeta_avanzado = self._crear_tarjeta(raiz)
        self._construir_avanzado(self.tarjeta_avanzado)

        # Tarjeta 4: Consola de progreso
        self.tarjeta_log = self._crear_tarjeta(raiz)
        self.tarjeta_log.pack(fill="both", expand=True, pady=(0, 14))

        ttk.Label(
            self.tarjeta_log, text="Registro de ejecución", style="Seccion.TLabel"
        ).pack(anchor="w", pady=(0, 6))

        self.texto_log = tk.Text(
            self.tarjeta_log,
            height=6,
            bg=BG_INPUT,
            fg=TEXT_MAIN,
            relief="flat",
            highlightthickness=1,
            highlightbackground=BORDER_LIGHT,
            font=("Consolas", 9),
            state="disabled",
            wrap="word",
        )
        self.texto_log.pack(fill="both", expand=True)

        # Barra inferior de acciones
        barra_inferior = tk.Frame(raiz, bg=BG_WINDOW)
        barra_inferior.pack(fill="x")

        ttk.Button(
            barra_inferior,
            text="Abrir carpeta de destino",
            style="Secundario.TButton",
            command=self._abrir_carpeta_destino,
        ).pack(side="left")

        tk.Checkbutton(
            barra_inferior,
            text="Abrir Word al terminar",
            variable=self.abrir_word_var,
            bg=BG_WINDOW,
            fg=TEXT_MAIN,
            activebackground=BG_WINDOW,
            activeforeground=BLUE_APPLE,
            selectcolor=SOFT_BLUE_BG,
            font=(FONT_FAMILY, 9),
            cursor="hand2",
        ).pack(side="left", padx=(14, 0))

        self.btn_generar = ttk.Button(
            barra_inferior,
            text="Generar informe",
            style="Primario.TButton",
            command=self._iniciar_proceso,
        )
        self.btn_generar.pack(side="right")

    def _construir_avanzado(self, padre: tk.Frame) -> None:
        ttk.Label(padre, text="Plantilla Word (.docx)", style="Ayuda.TLabel").pack(
            anchor="w"
        )
        fila_plantilla = tk.Frame(padre, bg=BG_CARD)
        fila_plantilla.pack(fill="x", pady=(2, 8))
        ttk.Entry(
            fila_plantilla, textvariable=self.plantilla_var, style="Ruta.TEntry"
        ).pack(side="left", fill="x", expand=True, padx=(0, 8))
        ttk.Button(
            fila_plantilla,
            text="Buscar...",
            style="Secundario.TButton",
            command=lambda: self._buscar_archivo(
                self.plantilla_var, [("Documento Word", "*.docx")]
            ),
        ).pack(side="right")

        ttk.Label(
            padre, text="Descripciones de alarmas (.json)", style="Ayuda.TLabel"
        ).pack(anchor="w")
        fila_json = tk.Frame(padre, bg=BG_CARD)
        fila_json.pack(fill="x", pady=(2, 0))
        ttk.Entry(fila_json, textvariable=self.json_var, style="Ruta.TEntry").pack(
            side="left", fill="x", expand=True, padx=(0, 8)
        )
        ttk.Button(
            fila_json,
            text="Buscar...",
            style="Secundario.TButton",
            command=lambda: self._buscar_archivo(
                self.json_var, [("Archivo JSON", "*.json")]
            ),
        ).pack(side="right")

    def _toggle_avanzado(self) -> None:
        self.avanzado_abierto = not self.avanzado_abierto
        if self.avanzado_abierto:
            self.lbl_toggle_avanzado.configure(
                text="▾ Rutas de plantilla y JSON (opcional)"
            )
            self.tarjeta_avanzado.pack(fill="x", pady=(0, 12), before=self.tarjeta_log)
        else:
            self.lbl_toggle_avanzado.configure(
                text="▸ Rutas de plantilla y JSON (opcional)"
            )
            self.tarjeta_avanzado.pack_forget()

    def _cambiar_modo(self) -> None:
        if self.modo_var.get() == "mensual":
            self.lbl_titulo_excel.configure(
                text="Archivos Excel de entrada (mensual)"
            )
            self.lbl_ayuda_excel.configure(
                text="Selecciona uno o varios archivos DA_WLAN_*.xls* para consolidar el mes."
            )
            self.btn_cargar_excel.configure(text="Seleccionar archivos...")
            self.salida_var.set(str(SALIDA_MENSUAL_DEFECTO))
            self.plantilla_var.set(str(PLANTILLA_MENSUAL_DEFECTO))
            self.json_var.set(str(JSON_MENSUAL_DEFECTO))
        else:
            self.lbl_titulo_excel.configure(
                text="Archivo Excel de entrada (semanal — solo 1 archivo)"
            )
            self.lbl_ayuda_excel.configure(
                text="Selecciona un único archivo DA_WLAN_*.xls* para el informe semanal."
            )
            self.btn_cargar_excel.configure(text="Seleccionar 1 archivo...")
            self.salida_var.set(str(SALIDA_SEMANAL_DEFECTO))
            self.plantilla_var.set(str(PLANTILLA_SEMANAL_DEFECTO))
            self.json_var.set(str(JSON_SEMANAL_DEFECTO))
            if len(self.archivos_excel) > 1:
                self.archivos_excel = [self.archivos_excel[0]]
                self._refrescar_lista()

    def _seleccionar_excel(self) -> None:
        filtros = [
            ("Excel WLAN", "DA_WLAN_*.xls;DA_WLAN_*.xlsx"),
            ("Archivos Excel", "*.xls;*.xlsx"),
        ]
        if self.modo_var.get() == "semanal":
            archivo = filedialog.askopenfilename(
                title="Seleccionar un único Excel semanal",
                filetypes=filtros,
            )
            if archivo:
                self.archivos_excel = [archivo]
                self._refrescar_lista()
        else:
            archivos = filedialog.askopenfilenames(
                title="Seleccionar archivos Excel mensuales",
                filetypes=filtros,
            )
            if archivos:
                existentes = set(self.archivos_excel)
                for ruta in archivos:
                    if ruta not in existentes:
                        self.archivos_excel.append(ruta)
                        existentes.add(ruta)
                self._refrescar_lista()

    def _limpiar_archivos(self) -> None:
        self.archivos_excel.clear()
        self._refrescar_lista()

    def _refrescar_lista(self) -> None:
        self.listbox_excel.delete(0, tk.END)
        for ruta in self.archivos_excel:
            self.listbox_excel.insert(tk.END, ruta)

    def _elegir_guardado_word(self) -> None:
        nombre_defecto = (
            "WLAN_mensual.docx"
            if self.modo_var.get() == "mensual"
            else "WLAN_semanal.docx"
        )
        ruta = filedialog.asksaveasfilename(
            title="Guardar Word resultante",
            initialfile=nombre_defecto,
            defaultextension=".docx",
            filetypes=[("Documento de Word", "*.docx")],
        )
        if ruta:
            self.salida_var.set(ruta)

    def _buscar_archivo(
        self, variable: tk.StringVar, filetypes: list[tuple[str, str]]
    ) -> None:
        ruta = filedialog.askopenfilename(filetypes=filetypes)
        if ruta:
            variable.set(ruta)

    def _escribir_log(self, mensaje: str) -> None:
        def _agregar() -> None:
            self.texto_log.configure(state="normal")
            self.texto_log.insert(tk.END, mensaje + "\n")
            self.texto_log.see(tk.END)
            self.texto_log.configure(state="disabled")

        self.after(0, _agregar)

    def _abrir_carpeta_destino(self) -> None:
        destino = Path(self.salida_var.get()).resolve().parent
        destino.mkdir(parents=True, exist_ok=True)
        if os.name == "nt":
            os.startfile(str(destino))  # type: ignore[attr-defined]
        else:
            subprocess.Popen(["xdg-open", str(destino)])

    def _abrir_archivo_word(self, ruta_archivo: str | Path) -> None:
        ruta_resuelta = Path(ruta_archivo).resolve()
        if not ruta_resuelta.exists():
            return
        try:
            if os.name == "nt":
                os.startfile(str(ruta_resuelta))  # type: ignore[attr-defined]
            else:
                subprocess.Popen(["xdg-open", str(ruta_resuelta)])
        except Exception as error:
            self._escribir_log(f"[AVISO] No se pudo abrir el Word automáticamente: {error}")

    def _iniciar_proceso(self) -> None:
        if self.procesando:
            return
        if not self.archivos_excel:
            messagebox.showwarning(
                "Archivo requerido",
                "Selecciona al menos un archivo Excel antes de generar el informe.",
            )
            return
        if self.modo_var.get() == "semanal" and len(self.archivos_excel) != 1:
            messagebox.showwarning(
                "Un solo archivo requerido",
                "En el informe semanal solo se permite adjuntar un único archivo Excel.",
            )
            return

        salida = self.salida_var.get().strip()
        if not salida:
            messagebox.showwarning(
                "Destino requerido",
                "Indica dónde deseas guardar el archivo Word resultante.",
            )
            return

        self.procesando = True
        self.btn_generar.configure(state="disabled", text="Generando...")

        modo = self.modo_var.get()
        archivos = list(self.archivos_excel)
        plantilla = self.plantilla_var.get().strip() or None
        json_desc = self.json_var.get().strip() or None
        debe_abrir_word = bool(self.abrir_word_var.get())

        threading.Thread(
            target=self._ejecutar_en_segundo_plano,
            args=(modo, archivos, plantilla, json_desc, salida, debe_abrir_word),
            daemon=True,
        ).start()

    def _ejecutar_en_segundo_plano(
        self,
        modo: str,
        archivos: list[str],
        plantilla: str | None,
        json_desc: str | None,
        salida: str,
        debe_abrir_word: bool,
    ) -> None:
        try:
            self._escribir_log("=== Iniciando generación del informe ===")
            if modo == "mensual":
                archivo_final = ejecutar_mensual(
                    rutas_excel=archivos,
                    ruta_plantilla=plantilla,
                    ruta_json=json_desc,
                    ruta_salida=salida,
                    progreso_cb=self._escribir_log,
                )
            else:
                archivo_final = ejecutar_semanal(
                    ruta_excel=archivos[0],
                    ruta_plantilla=plantilla,
                    archivo_descripciones=json_desc,
                    ruta_salida=salida,
                    progreso_cb=self._escribir_log,
                )

            if debe_abrir_word:
                self._escribir_log(f"Abriendo documento generado: {archivo_final}")
                self.after(0, lambda p=archivo_final: self._abrir_archivo_word(p))

            self.after(
                0,
                lambda: messagebox.showinfo(
                    "Informe completado",
                    f"El archivo Word se generó correctamente en:\n{archivo_final}",
                ),
            )
        except Exception as error:
            self._escribir_log(f"[ERROR] {error}")
            self.after(
                0,
                lambda: messagebox.showerror("Error al generar informe", str(error)),
            )
        finally:
            self.after(0, self._finalizar_estado)

    def _finalizar_estado(self) -> None:
        self.procesando = False
        self.btn_generar.configure(state="normal", text="Generar informe")


if __name__ == "__main__":
    activar_dpi_windows()
    app = InformesWLANApp()
    app.mainloop()