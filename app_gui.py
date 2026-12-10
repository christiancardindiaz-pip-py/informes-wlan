from __future__ import annotations

import os
from pathlib import Path
import queue
import re
import subprocess
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext

from Mensual.generar_informe_mensual import generar_informe_mensual
from Semanal.generar_informe_semanal import generar_informe as generar_informe_semanal

BASE_DIR = Path(__file__).resolve().parent


def _abrir_archivo_word(ruta_archivo: str | Path) -> None:
    ruta = Path(ruta_archivo).resolve()
    if not ruta.exists():
        raise FileNotFoundError(f"No se encontró el archivo generado: {ruta}")

    if sys.platform.startswith("win") and hasattr(os, "startfile"):
        os.startfile(str(ruta))  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(ruta)])
    else:
        subprocess.Popen(["xdg-open", str(ruta)])


class InformesWlanApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("Generador de Informes WLAN (Semanal / Mensual)")
        self.geometry("880x760")
        self.minsize(760, 580)

        self.cola_logs: queue.Queue[str] = queue.Queue()
        self.en_proceso = False
        self.rutas_dwlan: list[str] = []

        self.var_modo = tk.StringVar(value="semanal")
        self.var_plantilla = tk.StringVar(value="")
        self.var_json = tk.StringVar(value="")
        self.var_ticket_sem = tk.StringVar(value="")
        self.var_ticket_hist = tk.StringVar(value="")
        self.var_new_current = tk.StringVar(value="")
        self.var_current_alarms = tk.StringVar(value="")
        self.var_salida = tk.StringVar(value="")

        self._construir_ui()
        self._configurar_scroll_rueda()
        self._aplicar_valores_defecto_modo()
        self.after(100, self._procesar_cola_logs)

    def _construir_ui(self) -> None:
        self.canvas = tk.Canvas(self, highlightthickness=0)
        self.scrollbar = tk.Scrollbar(
            self, orient="vertical", command=self.canvas.yview
        )
        self.canvas.configure(yscrollcommand=self.scrollbar.set)

        self.scrollbar.pack(side="right", fill="y")
        self.canvas.pack(side="left", fill="both", expand=True)

        self.contenedor = tk.Frame(self.canvas)
        self.ventana_id = self.canvas.create_window(
            (0, 0), window=self.contenedor, anchor="nw"
        )

        self.contenedor.bind("<Configure>", self._actualizar_scroll_region)
        self.canvas.bind("<Configure>", self._ajustar_ancho_contenedor)

        pad_x = 12
        pad_y = 5

        # --- Tipo de informe ---
        marco_modo = tk.LabelFrame(
            self.contenedor, text="Tipo de Informe", padx=10, pady=8
        )
        marco_modo.pack(fill="x", padx=pad_x, pady=(10, 6))

        tk.Radiobutton(
            marco_modo,
            text="Informe Semanal (DA_WLAN* + plantilla_semanal.docx)",
            variable=self.var_modo,
            value="semanal",
            command=self._aplicar_valores_defecto_modo,
        ).pack(side="left", padx=(0, 20))

        tk.Radiobutton(
            marco_modo,
            text="Informe Mensual (múltiples DA_WLAN* + plantilla_mensual.docx)",
            variable=self.var_modo,
            value="mensual",
            command=self._aplicar_valores_defecto_modo,
        ).pack(side="left")

        # --- Sección DA_WLAN* uno debajo del otro ---
        marco_dwlan = tk.LabelFrame(
            self.contenedor,
            text="Archivos DA_WLAN* (uno por línea)",
            padx=10,
            pady=8,
        )
        marco_dwlan.pack(fill="x", padx=pad_x, pady=6)
        marco_dwlan.columnconfigure(0, weight=1)

        self.lista_dwlan = tk.Listbox(
            marco_dwlan, height=4, selectmode=tk.EXTENDED, activestyle="none"
        )
        self.lista_dwlan.grid(row=0, column=0, rowspan=3, sticky="nsew", padx=(0, 8))

        scroll_dwlan = tk.Scrollbar(
            marco_dwlan, orient="vertical", command=self.lista_dwlan.yview
        )
        scroll_dwlan.grid(row=0, column=1, rowspan=3, sticky="ns", padx=(0, 8))
        self.lista_dwlan.configure(yscrollcommand=scroll_dwlan.set)

        tk.Button(
            marco_dwlan,
            text="Seleccionar / Añadir...",
            command=self._elegir_dwlan,
            padx=8,
        ).grid(row=0, column=2, sticky="ew", pady=(0, 4))

        tk.Button(
            marco_dwlan,
            text="Quitar seleccionado",
            command=self._quitar_dwlan_seleccionado,
            padx=8,
        ).grid(row=1, column=2, sticky="ew", pady=2)

        tk.Button(
            marco_dwlan,
            text="Limpiar lista",
            command=self._limpiar_lista_dwlan,
            padx=8,
        ).grid(row=2, column=2, sticky="ew", pady=(4, 0))

        # --- Demás archivos de entrada y salida ---
        marco_archivos = tk.LabelFrame(
            self.contenedor, text="Archivos de Entrada y Salida", padx=10, pady=8
        )
        marco_archivos.pack(fill="x", padx=pad_x, pady=6)
        marco_archivos.columnconfigure(1, weight=1)

        self._agregar_fila_archivo(
            marco_archivos, 0, "Plantilla Word:", self.var_plantilla, self._elegir_plantilla
        )
        self._agregar_fila_archivo(
            marco_archivos, 1, "JSON Alarmas:", self.var_json, self._elegir_json
        )
        self._agregar_fila_archivo(
            marco_archivos,
            2,
            "Tickets Semanales (ticket_sem):",
            self.var_ticket_sem,
            self._elegir_ticket_sem,
        )
        self._agregar_fila_archivo(
            marco_archivos,
            3,
            "Tickets Históricos (ticket_hist):",
            self.var_ticket_hist,
            self._elegir_ticket_hist,
        )
        self._agregar_fila_archivo(
            marco_archivos,
            4,
            "Alarmas LS (NewCurrent*):",
            self.var_new_current,
            self._elegir_new_current,
        )
        self._agregar_fila_archivo(
            marco_archivos,
            5,
            "Alarmas AP (CurrentAlarms*):",
            self.var_current_alarms,
            self._elegir_current_alarms,
        )
        self._agregar_fila_archivo(
            marco_archivos,
            6,
            "Archivo Word Salida:",
            self.var_salida,
            self._elegir_salida,
        )

        # --- Botones de acción ---
        marco_acciones = tk.Frame(self.contenedor, padx=10, pady=6)
        marco_acciones.pack(fill="x", padx=pad_x)

        self.btn_generar = tk.Button(
            marco_acciones,
            text="Generar y Abrir Word",
            command=self._iniciar_generacion,
            padx=16,
            pady=6,
        )
        self.btn_generar.pack(side="left")

        tk.Button(
            marco_acciones,
            text="Limpiar Log",
            command=self._limpiar_log,
            padx=12,
            pady=6,
        ).pack(side="left", padx=(10, 0))

        # --- Registro de progreso ---
        marco_log = tk.LabelFrame(
            self.contenedor, text="Registro de Progreso", padx=10, pady=6
        )
        marco_log.pack(fill="both", expand=True, padx=pad_x, pady=(4, pad_y + 8))

        self.txt_log = scrolledtext.ScrolledText(
            marco_log, height=12, state="disabled", wrap="word", font=("Consolas", 9)
        )
        self.txt_log.pack(fill="both", expand=True)

    def _actualizar_scroll_region(self, _event=None) -> None:
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))

    def _ajustar_ancho_contenedor(self, event) -> None:
        self.canvas.itemconfigure(self.ventana_id, width=event.width)

    def _on_mousewheel(self, event) -> None:
        if event.num == 4:
            self.canvas.yview_scroll(-3, "units")
        elif event.num == 5:
            self.canvas.yview_scroll(3, "units")
        else:
            pasos = int(-1 * (event.delta / 120)) if event.delta else 0
            if pasos == 0 and event.delta:
                pasos = -1 if event.delta > 0 else 1
            self.canvas.yview_scroll(pasos * 3, "units")

    def _vincular_rueda_recursivo(self, widget) -> None:
        widget.bind("<MouseWheel>", self._on_mousewheel, add="+")
        widget.bind("<Button-4>", self._on_mousewheel, add="+")
        widget.bind("<Button-5>", self._on_mousewheel, add="+")
        for hijo in widget.winfo_children():
            self._vincular_rueda_recursivo(hijo)

    def _configurar_scroll_rueda(self) -> None:
        self._vincular_rueda_recursivo(self)

    def _refrescar_lista_dwlan(self) -> None:
        self.lista_dwlan.delete(0, "end")
        for ruta in self.rutas_dwlan:
            self.lista_dwlan.insert("end", ruta)

    def _agregar_fila_archivo(
        self,
        parent: tk.LabelFrame,
        fila: int,
        etiqueta: str,
        variable: tk.StringVar,
        comando_examinar,
    ) -> None:
        tk.Label(parent, text=etiqueta, anchor="w").grid(
            row=fila, column=0, sticky="w", padx=(0, 8), pady=3
        )
        tk.Entry(parent, textvariable=variable).grid(
            row=fila, column=1, sticky="ew", pady=3
        )
        tk.Button(parent, text="Examinar...", command=comando_examinar, padx=8).grid(
            row=fila, column=2, sticky="e", padx=(8, 0), pady=3
        )

    def _buscar_patron(self, carpetas: list[Path], patron: str) -> list[str]:
        hallados: list[str] = []
        for c in carpetas:
            if c.exists():
                for p in sorted(c.glob(patron)):
                    if p.is_file() and not p.name.startswith("~$"):
                        hallados.append(str(p.resolve()))
        return hallados

    def _aplicar_valores_defecto_modo(self) -> None:
        es_semanal = self.var_modo.get() == "semanal"
        sub = BASE_DIR / ("Semanal" if es_semanal else "Mensual")
        datos = sub / "data"
        salida_def = sub / "output" / (
            "WLAN_semanal.docx" if es_semanal else "WLAN_mensual.docx"
        )
        plantilla_def = datos / (
            "plantilla_semanal.docx" if es_semanal else "plantilla_mensual.docx"
        )
        json_def = datos / "descripciones_alarmas.json"

        carpetas_busqueda = [datos, sub, BASE_DIR, BASE_DIR / "data"]

        dwlans = self._buscar_patron(carpetas_busqueda, "DA_WLAN*.xls*")
        if es_semanal:
            self.rutas_dwlan = [dwlans[0]] if dwlans else []
        else:
            self.rutas_dwlan = dwlans
        self._refrescar_lista_dwlan()

        self.var_plantilla.set(str(plantilla_def) if plantilla_def.exists() else "")
        self.var_json.set(str(json_def) if json_def.exists() else "")

        t_sem = self._buscar_patron(carpetas_busqueda, "ticket_sem*.xls*")
        t_hist = self._buscar_patron(carpetas_busqueda, "ticket_hist*.xls*")
        nc = self._buscar_patron(carpetas_busqueda, "NewCurrent*.xls*")
        ca = self._buscar_patron(carpetas_busqueda, "CurrentAlarms*.xlsx") + self._buscar_patron(
            carpetas_busqueda, "CurrentAlarms*.xls"
        )

        self.var_ticket_sem.set(t_sem[0] if t_sem else "")
        self.var_ticket_hist.set(t_hist[0] if t_hist else "")
        self.var_new_current.set(nc[0] if nc else "")
        self.var_current_alarms.set(ca[0] if ca else "")
        self.var_salida.set(str(salida_def))
        self._configurar_scroll_rueda()

    def _elegir_dwlan(self) -> None:
        tipos = [("Archivos Excel", "*.xls *.xlsx"), ("Todos los archivos", "*.*")]
        if self.var_modo.get() == "semanal":
            elegido = filedialog.askopenfilename(title="Seleccionar DA_WLAN*", filetypes=tipos)
            if elegido:
                self.rutas_dwlan = [str(Path(elegido).resolve())]
                self._refrescar_lista_dwlan()
        else:
            elegidos = filedialog.askopenfilenames(
                title="Seleccionar uno o más DA_WLAN*", filetypes=tipos
            )
            if elegidos:
                existentes = set(self.rutas_dwlan)
                for item in elegidos:
                    res = str(Path(item).resolve())
                    if res not in existentes:
                        existentes.add(res)
                        self.rutas_dwlan.append(res)
                self._refrescar_lista_dwlan()

    def _quitar_dwlan_seleccionado(self) -> None:
        seleccion = list(self.lista_dwlan.curselection())
        if not seleccion:
            return
        for idx in reversed(seleccion):
            if 0 <= idx < len(self.rutas_dwlan):
                del self.rutas_dwlan[idx]
        self._refrescar_lista_dwlan()

    def _limpiar_lista_dwlan(self) -> None:
        self.rutas_dwlan.clear()
        self._refrescar_lista_dwlan()

    def _elegir_plantilla(self) -> None:
        elegido = filedialog.askopenfilename(
            title="Seleccionar plantilla Word",
            filetypes=[("Documento Word", "*.docx"), ("Todos los archivos", "*.*")],
        )
        if elegido:
            self.var_plantilla.set(elegido)

    def _elegir_json(self) -> None:
        elegido = filedialog.askopenfilename(
            title="Seleccionar descripciones_alarmas.json",
            filetypes=[("Archivo JSON", "*.json"), ("Todos los archivos", "*.*")],
        )
        if elegido:
            self.var_json.set(elegido)

    def _elegir_ticket_sem(self) -> None:
        elegido = filedialog.askopenfilename(
            title="Seleccionar ticket_sem",
            filetypes=[("Archivos Excel", "*.xls *.xlsx"), ("Todos los archivos", "*.*")],
        )
        if elegido:
            self.var_ticket_sem.set(elegido)

    def _elegir_ticket_hist(self) -> None:
        elegido = filedialog.askopenfilename(
            title="Seleccionar ticket_hist",
            filetypes=[("Archivos Excel", "*.xls *.xlsx"), ("Todos los archivos", "*.*")],
        )
        if elegido:
            self.var_ticket_hist.set(elegido)

    def _elegir_new_current(self) -> None:
        elegido = filedialog.askopenfilename(
            title="Seleccionar NewCurrent* (Alarmas LS)",
            filetypes=[("Archivos Excel", "*.xls *.xlsx"), ("Todos los archivos", "*.*")],
        )
        if elegido:
            self.var_new_current.set(elegido)

    def _elegir_current_alarms(self) -> None:
        elegido = filedialog.askopenfilename(
            title="Seleccionar CurrentAlarms* (Alarmas AP)",
            filetypes=[("Archivos Excel", "*.xlsx *.xls"), ("Todos los archivos", "*.*")],
        )
        if elegido:
            self.var_current_alarms.set(elegido)

    def _elegir_salida(self) -> None:
        elegido = filedialog.asksaveasfilename(
            title="Guardar informe Word como",
            defaultextension=".docx",
            filetypes=[("Documento Word", "*.docx")],
        )
        if elegido:
            self.var_salida.set(elegido)

    def _log_threadsafe(self, msg: str) -> None:
        self.cola_logs.put(str(msg))

    def _procesar_cola_logs(self) -> None:
        while not self.cola_logs.empty():
            msg = self.cola_logs.get_nowait()
            self.txt_log.configure(state="normal")
            self.txt_log.insert("end", msg + "\n")
            self.txt_log.see("end")
            self.txt_log.configure(state="disabled")
        self.after(100, self._procesar_cola_logs)

    def _limpiar_log(self) -> None:
        self.txt_log.configure(state="normal")
        self.txt_log.delete("1.0", "end")
        self.txt_log.configure(state="disabled")

    def _iniciar_generacion(self) -> None:
        if self.en_proceso:
            return

        if not self.rutas_dwlan:
            messagebox.showwarning(
                "Falta archivo", "Selecciona al menos un archivo DA_WLAN*."
            )
            return

        rutas_dwlan = list(self.rutas_dwlan)
        modo = self.var_modo.get()
        plantilla = self.var_plantilla.get().strip() or None
        json_path = self.var_json.get().strip() or None
        ticket_sem = self.var_ticket_sem.get().strip() or None
        ticket_hist = self.var_ticket_hist.get().strip() or None
        new_current = self.var_new_current.get().strip() or None
        current_alarms = self.var_current_alarms.get().strip() or None
        salida = self.var_salida.get().strip() or None

        self.en_proceso = True
        self.btn_generar.configure(state="disabled")
        self._log_threadsafe(f"--- Iniciando generación ({modo}) ---")

        def tarea() -> None:
            try:
                if modo == "semanal":
                    resultado = generar_informe_semanal(
                        ruta_excel=rutas_dwlan[0],
                        ruta_plantilla=plantilla,
                        archivo_descripciones=json_path,
                        ruta_salida=salida,
                        progreso_cb=self._log_threadsafe,
                        ruta_ticket_sem=ticket_sem,
                        ruta_ticket_hist=ticket_hist,
                        ruta_new_current=new_current,
                        ruta_current_alarms=current_alarms,
                    )
                else:
                    resultado = generar_informe_mensual(
                        rutas_excel=rutas_dwlan,
                        ruta_plantilla=plantilla,
                        ruta_json=json_path,
                        ruta_salida=salida,
                        progreso_cb=self._log_threadsafe,
                        ruta_ticket_sem=ticket_sem,
                        ruta_ticket_hist=ticket_hist,
                        ruta_new_current=new_current,
                        ruta_current_alarms=current_alarms,
                    )
                self.after(0, lambda: self._finalizar_ok(str(resultado)))
            except Exception as exc:
                self.after(0, lambda err=str(exc): self._finalizar_error(err))

        threading.Thread(target=tarea, daemon=True).start()

    def _finalizar_ok(self, ruta_resultado: str) -> None:
        self.en_proceso = False
        self.btn_generar.configure(state="normal")
        self._log_threadsafe(f"[OK] Generado: {ruta_resultado}")
        try:
            _abrir_archivo_word(ruta_resultado)
            self._log_threadsafe("Abriendo documento Word automáticamente...")
        except Exception as exc_open:
            self._log_threadsafe(f"[AVISO] No se pudo abrir el Word automáticamente: {exc_open}")
        messagebox.showinfo(
            "Informe generado",
            f"El informe se guardó y se abrió automáticamente:\n{ruta_resultado}",
        )

    def _finalizar_error(self, mensaje_error: str) -> None:
        self.en_proceso = False
        self.btn_generar.configure(state="normal")
        self._log_threadsafe(f"[ERROR] {mensaje_error}")
        messagebox.showerror("Error al generar informe", mensaje_error)


if __name__ == "__main__":
    app = InformesWlanApp()
    app.mainloop()