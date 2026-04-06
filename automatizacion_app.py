"""
Automatización: Excel → OnePortal ERP
El programa avanza a la velocidad del portal.

REQUISITOS:
    pip install playwright openpyxl
    py -m playwright install chromium
"""

import logging
import threading
import tkinter as tk
from tkinter import scrolledtext, messagebox, filedialog
from pathlib import Path
from playwright.sync_api import sync_playwright, TimeoutError as PlaywrightTimeout
import openpyxl

# ──────────────────────────────────────────────
# CONFIGURACIÓN
# ──────────────────────────────────────────────
URL_LOGIN = "https://portal.distrinando.com.ar/Login/SignOut"
TIMEOUT   = 60000

CUENTAS = {
    "MODA NORTE": {
        "usuario":   "moda_norte",
        "password":  "1520",
        "btn_orden": "a.ico_new_sales.icon_bac1",
    },
    "MODA CUYO": {
        "usuario":   "moda_cuyo",
        "password":  "1520",
        "btn_orden": "a.ico_new_sales.icon_bac1",
    },
    "MODA CÓRDOBA": {
        "usuario":   "moda_cordoba",
        "password":  "1520",
        "btn_orden": "a.ico_new_sales.icon_bac1",
    },
}

class SesionError(Exception):
    """Se lanza cuando el sistema detecta un fallo de sesión (TD = 0)."""

log = logging.getLogger("automatizacion")
log.setLevel(logging.INFO)
file_handler = logging.FileHandler("carga.log", encoding="utf-8")
file_handler.setFormatter(logging.Formatter("%(asctime)s  %(levelname)s  %(message)s"))
log.addHandler(file_handler)


# ──────────────────────────────────────────────
# HELPERS
# ──────────────────────────────────────────────

def click(page, selector):
    el = page.locator(selector)
    el.wait_for(state="visible", timeout=TIMEOUT)
    el.click()

def escribir(page, selector, texto):
    el = page.locator(selector)
    el.wait_for(state="visible", timeout=TIMEOUT)
    el.fill(texto)

def esperar(page, selector):
    page.locator(selector).wait_for(state="visible", timeout=TIMEOUT)


# ──────────────────────────────────────────────
# LEER EXCEL
# ──────────────────────────────────────────────

def leer_excel(ruta_archivo, nombre_hoja, fila_inicio=2):
    wb = openpyxl.load_workbook(ruta_archivo, data_only=True)
    if nombre_hoja not in wb.sheetnames:
        raise Exception(f"No se encontró la pestaña '{nombre_hoja}'.\nPestañas: {', '.join(wb.sheetnames)}")
    ws = wb[nombre_hoja]
    items = []
    for i, fila in enumerate(ws.iter_rows(min_row=fila_inicio, values_only=True), start=fila_inicio):
        sku      = str(fila[0]).strip() if fila[0] is not None else ""
        cantidad = str(fila[1]).strip() if fila[1] is not None else ""
        if sku and cantidad and sku != "None":
            items.append({"fila": i, "sku": sku, "cantidad": cantidad})
    log.info(f"Se encontraron {len(items)} SKUs.")
    return items


# ──────────────────────────────────────────────
# PASOS DEL ERP
# ──────────────────────────────────────────────

def paso1_login(page, cuenta):
    log.info("Paso 1: Login...")
    page.goto(URL_LOGIN)
    escribir(page, "#username", cuenta["usuario"])
    escribir(page, "#password", cuenta["password"])
    click(page, "button.btn.btn-lg.btn-primary.btn-block")
    try:
        boton_ok = page.locator("button#Login.btn.btn-primary")
        boton_ok.wait_for(state="visible", timeout=10000)
        boton_ok.click()
        boton_ok.wait_for(state="hidden", timeout=TIMEOUT)
    except PlaywrightTimeout:
        pass
    esperar(page, "a.dropdown-toggle.usuario")
    log.info("  Login OK.")


URL_NUEVA_ORDEN = "https://portal.distrinando.com.ar/Sales/SalesOrder/ActionPurchaseOrder?ActionPurchaseOrder=Add&IdPO=0&fromController=SalesOrder"

def paso2_agregar_orden(page):
    log.info("Paso 2: Agregar Orden de Venta...")
    page.goto(URL_NUEVA_ORDEN)
    esperar(page, "#btnsearchCustomer")


def paso3_seleccionar_cliente(page, nombre_cliente):
    log.info(f"Paso 3: Cliente '{nombre_cliente}'...")
    click(page, "#btnsearchCustomer")
    escribir(page, "#txtNameBP", nombre_cliente)
    click(page, "#SearchVendor")
    boton = page.locator("button.btn.btn-primary.btn-xs").first
    boton.wait_for(state="visible", timeout=TIMEOUT)
    boton.click()
    esperar(page, "#btnNewList")
    log.info("  Cliente OK.")


def paso6_finalizar(page, observaciones):
    log.info("Paso 6: Finalizando orden...")
    # Ir a pestaña General / Envío
    click(page, "a:has-text('General / Envío')")
    # Escribir observaciones
    escribir(page, "#Comments", observaciones)
    log.info("  Observaciones escritas.")
    # Volver a pestaña Información
    click(page, "a:has-text('Información')")
    esperar(page, "#CompletarDatosAll")
    # Completar Datos
    click(page, "#CompletarDatosAll")
    log.info("  Completar Datos pulsado. Orden finalizada.")


def paso4y5_cargar_sku(page, sku, cantidad, indice, modo_seguro=True):
    # Abrir formulario → esperar campo SKU vacío y listo
    click(page, "#btnNewList")
    campo_sku = page.locator("#UDF_Code")
    campo_sku.wait_for(state="visible", timeout=TIMEOUT)
    page.wait_for_function("document.querySelector('#UDF_Code').value === ''", timeout=TIMEOUT)

    # Escribir SKU y buscar — con reintento si el checkbox no aparece o no queda marcado
    procesando = page.locator("#assets-data-table-ListItems_processing")
    checkbox = page.locator("input[id^='ckSelectItem_']").first

    campo_sku.fill(sku)
    for intento in range(5):
        click(page, "#SearchItems")

        # Esperar que "Procesando" desaparezca
        try:
            procesando.wait_for(state="visible", timeout=3000)
            procesando.wait_for(state="hidden", timeout=TIMEOUT)
        except PlaywrightTimeout:
            pass  # Si fue tan rápido que no apareció, continuar

        # Verificar si el checkbox apareció; si no, volver a buscar
        try:
            checkbox.wait_for(state="visible", timeout=3000)
        except PlaywrightTimeout:
            log.warning(f"  Checkbox no apareció, reintentando búsqueda ({intento + 1}/5)...")
            continue

        # Marcar el checkbox vía JS y verificar
        page.evaluate("document.querySelector('input[id^=\"ckSelectItem_\"]').click()")
        if page.evaluate("document.querySelector('input[id^=\"ckSelectItem_\"]').checked"):
            break
        log.warning(f"  Checkbox no marcado, reintentando búsqueda ({intento + 1}/5)...")
    else:
        raise Exception(f"No se pudo marcar el checkbox del SKU {sku} tras 5 intentos")

    # Elegir → esperar campo cantidad
    click(page, "#btnChoose")
    campo = page.locator(f"#txtcount{indice}")
    campo.wait_for(state="visible", timeout=TIMEOUT)

    # Capturar subtotal actual antes de editar
    valor_anterior = page.locator(f"#td{indice}").inner_text()

    # Escribir cantidad → esperar confirmación .valid
    campo.fill(cantidad)
    page.keyboard.press("Tab")
    page.locator(f"#txtcount{indice}.valid").wait_for(state="visible", timeout=TIMEOUT)

    # Esperar que el subtotal cambie (indica que el sistema procesó la cantidad)
    # Si no cambia (precio 0), continuar igual después de un tiempo razonable
    try:
        page.wait_for_function(
            f"document.querySelector('#td{indice}').innerText !== '{valor_anterior}'",
            timeout=5000
        )
    except PlaywrightTimeout:
        pass

    # Verificar que el precio no sea 0 (indicaría fallo de sesión)
    if modo_seguro:
        precio = page.locator(f"#txt{indice}").input_value().strip()
        if precio in ("0", "0,0000", "0.0000", "0,00", "0.00"):
            raise SesionError(f"SKU {sku}: precio es 0, posible fallo de sesión")

    log.info(f"  SKU {sku} → {cantidad} ✓")


# ──────────────────────────────────────────────
# EJECUTAR CARGA
# ──────────────────────────────────────────────

def ejecutar_carga(items, cuenta, nombre_cliente, observaciones, modo_seguro, callback_log, callback_fin):
    try:
        p       = sync_playwright().start()
        browser = p.chromium.launch(headless=False)
        page    = browser.new_page()

        MAX_REINICIOS = 5
        for reinicio in range(MAX_REINICIOS):
            if reinicio > 0:
                callback_log(f"\n⚠ Reinicio #{reinicio} — navegando a login...\n")

            paso1_login(page, cuenta)
            paso2_agregar_orden(page)
            paso3_seleccionar_cliente(page, nombre_cliente)

            exitosos, fallidos = [], []
            sesion_fallida = False
            callback_log(f"Cargando {len(items)} SKUs...\n")

            for indice, item in enumerate(items):
                sku      = item["sku"]
                cantidad = item["cantidad"]
                callback_log(f"→ SKU: {sku}  |  Cantidad: {cantidad}")
                try:
                    paso4y5_cargar_sku(page, sku, cantidad, indice, modo_seguro)
                    exitosos.append(item)
                    callback_log("  ✓ OK\n")
                except SesionError as e:
                    log.error(f"Fallo de sesión en SKU {sku}: {e}")
                    callback_log(f"  ✗ Fallo de sesión detectado — reiniciando navegador...\n")
                    sesion_fallida = True
                    break
                except Exception as e:
                    log.error(f"Error SKU {sku}: {e}")
                    page.screenshot(path=f"error_sku_{sku}.png")
                    fallidos.append(item)
                    callback_log(f"  ✗ Error: {e}\n")

            if not sesion_fallida:
                break
        else:
            callback_log(f"\n✗ Se alcanzó el límite de {MAX_REINICIOS} reinicios.\n")

        callback_log(f"\n{'='*40}")
        callback_log(f"RESUMEN: {len(exitosos)} exitosos | {len(fallidos)} fallidos")
        if fallidos:
            callback_log("SKUs con error:")
            for f in fallidos:
                callback_log(f"  Fila {f['fila']} → {f['sku']}")
        callback_log(f"{'='*40}\n")

        if observaciones:
            callback_log("Escribiendo observaciones y completando datos...")
            paso6_finalizar(page, observaciones)
            callback_log("✔ Orden completada. Navegador abierto — cerralo cuando quieras.")
        else:
            callback_log("✔ SKUs cargados. Navegador abierto — cerralo cuando quieras.")

    except Exception as e:
        log.error(f"Error general: {e}")
        callback_log(f"\n✗ Error general: {e}\n")
    finally:
        callback_fin()


# ──────────────────────────────────────────────
# INTERFAZ GRÁFICA
# ──────────────────────────────────────────────

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Cargador de SKUs — OnePortal")
        self.resizable(False, False)
        self.configure(bg="#1a1a2e")
        self.ruta_excel = ""
        self._build_ui()
        self._center_window()

    def _center_window(self):
        self.update_idletasks()
        w, h = 560, 620
        x = (self.winfo_screenwidth()  - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"{w}x{h}+{x}+{y}")

    def _build_ui(self):
        BG      = "#1a1a2e"
        CARD    = "#16213e"
        ACCENT  = "#0f3460"
        GREEN   = "#00d4aa"
        TEXT    = "#e0e0e0"
        SUBTEXT = "#8892a4"
        FONT    = ("Consolas", 10)
        FONT_SM = ("Consolas", 9)

        tk.Label(self, text="CARGADOR DE SKUs", font=("Consolas", 16, "bold"),
                 bg=BG, fg=GREEN).pack(pady=(24, 2))
        tk.Label(self, text="OnePortal ERP  ←  Excel",
                 font=FONT_SM, bg=BG, fg=SUBTEXT).pack(pady=(0, 16))

        card = tk.Frame(self, bg=CARD, padx=24, pady=20)
        card.pack(fill="x", padx=24)

        # ── Cuenta
        tk.Label(card, text="🔑  Cuenta", font=FONT_SM, bg=CARD, fg=SUBTEXT, anchor="w")\
            .pack(fill="x", pady=(0, 4))
        self.var_cuenta = tk.StringVar(value=list(CUENTAS.keys())[0])
        om = tk.OptionMenu(card, self.var_cuenta, *CUENTAS.keys())
        om.configure(font=FONT_SM, bg=ACCENT, fg=TEXT, relief="flat",
                     activebackground=ACCENT, highlightthickness=0)
        om["menu"].configure(font=FONT_SM, bg=ACCENT, fg=TEXT)
        om.pack(fill="x", ipady=4)

        # ── Excel
        tk.Label(card, text="📂  Archivo Excel", font=FONT_SM, bg=CARD, fg=SUBTEXT, anchor="w")\
            .pack(fill="x", pady=(0, 4))
        fila_excel = tk.Frame(card, bg=CARD)
        fila_excel.pack(fill="x")
        self.lbl_archivo = tk.Label(fila_excel, text="Ningún archivo seleccionado",
            font=FONT_SM, bg=ACCENT, fg=SUBTEXT, anchor="w", padx=8, pady=6)
        self.lbl_archivo.pack(side="left", fill="x", expand=True)
        tk.Button(fila_excel, text="Buscar", font=FONT_SM, bg=GREEN, fg="#0a0a1a",
            relief="flat", cursor="hand2", padx=10, activebackground="#00b894",
            command=self._buscar_excel).pack(side="left", padx=(8, 0), ipady=6)

        # ── Pestaña
        tk.Label(card, text="📋  Pestaña del Excel", font=FONT_SM, bg=CARD, fg=SUBTEXT, anchor="w")\
            .pack(fill="x", pady=(12, 2))
        self.e_hoja = tk.Entry(card, font=FONT, bg=ACCENT, fg=TEXT, relief="flat", insertbackground=GREEN)
        self.e_hoja.insert(0, "CALZADO")
        self.e_hoja.pack(fill="x", ipady=6)

        # ── Cliente
        tk.Label(card, text="👤  Nombre del cliente", font=FONT_SM, bg=CARD, fg=SUBTEXT, anchor="w")\
            .pack(fill="x", pady=(12, 2))
        self.e_cliente = tk.Entry(card, font=FONT, bg=ACCENT, fg=TEXT, relief="flat", insertbackground=GREEN)
        self.e_cliente.insert(0, "AVENDAÑO")
        self.e_cliente.pack(fill="x", ipady=6)

        # ── Observaciones
        tk.Label(card, text="📝  Observaciones", font=FONT_SM, bg=CARD, fg=SUBTEXT, anchor="w")\
            .pack(fill="x", pady=(12, 2))
        self.e_obs = tk.Entry(card, font=FONT, bg=ACCENT, fg=TEXT, relief="flat", insertbackground=GREEN)
        self.e_obs.pack(fill="x", ipady=6)

        # ── Modo seguro
        self.var_modo_seguro = tk.BooleanVar(value=True)
        tk.Checkbutton(card, text="🛡  Modo seguro (reiniciar si TD = 0)",
            variable=self.var_modo_seguro, font=FONT_SM, bg=CARD, fg=TEXT,
            selectcolor=ACCENT, activebackground=CARD, activeforeground=GREEN,
            cursor="hand2").pack(anchor="w", pady=(12, 0))

        # ── Botón
        self.btn_iniciar = tk.Button(self, text="▶  INICIAR CARGA",
            font=("Consolas", 12, "bold"), bg=GREEN, fg="#0a0a1a",
            relief="flat", cursor="hand2", activebackground="#00b894",
            command=self._iniciar)
        self.btn_iniciar.pack(fill="x", padx=24, pady=(20, 8), ipady=10)

        # ── Log
        tk.Label(self, text="LOG", font=FONT_SM, bg=BG, fg=SUBTEXT, anchor="w").pack(fill="x", padx=24)
        self.log_box = scrolledtext.ScrolledText(self, font=("Consolas", 9),
            bg="#0d0d1a", fg="#00d4aa", relief="flat", state="disabled", height=14)
        self.log_box.pack(fill="both", padx=24, pady=(4, 20), expand=True)

    def _buscar_excel(self):
        ruta = filedialog.askopenfilename(
            title="Seleccioná el archivo Excel",
            filetypes=[("Archivos Excel", "*.xlsx *.xls"), ("Todos", "*.*")])
        if ruta:
            self.ruta_excel = ruta
            self.lbl_archivo.config(text=Path(ruta).name, fg="#e0e0e0")

    def _log(self, mensaje):
        def _update():
            self.log_box.configure(state="normal")
            self.log_box.insert("end", mensaje + "\n")
            self.log_box.see("end")
            self.log_box.configure(state="disabled")
        self.after(0, _update)

    def _habilitar_boton(self):
        self.after(0, lambda: self.btn_iniciar.configure(state="normal", text="▶  INICIAR CARGA"))

    def _iniciar(self):
        ruta    = self.ruta_excel
        hoja    = self.e_hoja.get().strip()
        cliente = self.e_cliente.get().strip()
        obs         = self.e_obs.get().strip()
        modo_seguro = self.var_modo_seguro.get()
        cuenta      = CUENTAS[self.var_cuenta.get()]

        if not ruta:
            messagebox.showerror("Error", "Seleccioná un archivo Excel primero."); return
        if not Path(ruta).exists():
            messagebox.showerror("Error", "El archivo no existe o fue movido."); return
        if not hoja:
            messagebox.showerror("Error", "Ingresá el nombre de la pestaña."); return
        if not cliente:
            messagebox.showerror("Error", "Ingresá el nombre del cliente."); return

        self.btn_iniciar.configure(state="disabled", text="⏳  Procesando...")
        self._log("Iniciando carga...")
        self._log(f"Archivo  : {Path(ruta).name}")
        self._log(f"Hoja     : {hoja}")
        self._log(f"Cliente  : {cliente}")
        self._log(f"Obs      : {obs or '(sin observaciones)'}\n")

        def tarea():
            try:
                items = leer_excel(ruta, hoja)
                if not items:
                    self._log("⚠ No se encontraron SKUs."); self._habilitar_boton(); return
                self._log(f"✓ {len(items)} SKUs leídos.\n")
                ejecutar_carga(items, cuenta, cliente, obs, modo_seguro, self._log, self._habilitar_boton)
            except Exception as e:
                self._log(f"✗ Error: {e}"); self._habilitar_boton()

        threading.Thread(target=tarea, daemon=True).start()


if __name__ == "__main__":
    app = App()
    app.mainloop()