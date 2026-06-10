"""
Buscador de registros mineros peruanos (RECPO + Mineros Formalizados) - GUI
API: https://mineros-peru.vercel.app
Estilo monocromo Macintosh clasico
"""

import re
import time
import threading
import tkinter as tk
from datetime import date
from typing import Optional
from tkinter import filedialog, messagebox

import pandas as pd
import requests

API_MINERIA = "https://mineros-peru.vercel.app/api/mineria"
API_HEALTH  = "https://mineros-peru.vercel.app/api/health"

BATCH_SIZE = 100
DELAY_API  = 0.1
TIMEOUTS   = [5, 10, 15]

COLS_EXPORT = [
    "ruc", "en_recpo", "en_formalizado", "declarante",
    "nro_registro", "condicion", "situacion",
    "minero_formalizado", "cod_unico", "derecho_minero",
    "depto", "provincia", "distrito",
    "numero_resolucion", "fecha_rd", "nro_socios", "region_pdf",
    "error",
]

FORM_FIELDS = [
    "cod_unico", "derecho_minero", "depto", "provincia", "distrito",
    "numero_resolucion", "fecha_rd", "nro_socios", "region_pdf",
]

CAMPOS_ETIQUETAS = [
    ("ruc",               "RUC"),
    ("en_recpo",          "En RECPO"),
    ("en_formalizado",    "En Formalizado"),
    ("declarante",        "Declarante"),
    ("nro_registro",      "Nro Registro"),
    ("condicion",         "Condicion"),
    ("situacion",         "Situacion"),
    ("minero_formalizado","Minero Formalizado"),
    ("cod_unico",         "Cod Unico"),
    ("derecho_minero",    "Derecho Minero"),
    ("depto",             "Departamento"),
    ("provincia",         "Provincia"),
    ("distrito",          "Distrito"),
    ("numero_resolucion", "Nro Resolucion"),
    ("fecha_rd",          "Fecha RD"),
    ("nro_socios",        "Nro Socios"),
    ("region_pdf",        "Region PDF"),
]

FORMATOS = ["xlsx", "csv", "txt", "parquet", "html"]

BG        = "#FFFFFF"
FG        = "#000000"
SEPARADOR = "#DDDDDD"
LOG_OK    = "#006600"
LOG_ERR   = "#CC0000"

FONT       = ("Courier New", 9)
FONT_BOLD  = ("Courier New", 9, "bold")
FONT_TITLE = ("Courier New", 10, "bold")
FONT_SMALL = ("Courier New", 8)

PLACEHOLDER = (
    "Ingresa multiples RUCs separados por coma o por linea:\n"
    "\n"
    "Ejemplo por coma:\n"
    "20613009630,10178863431,10190686537\n"
    "\n"
    "Ejemplo por linea:\n"
    "20613009630\n"
    "10178863431\n"
    "10190686537"
)


def validar_ruc(ruc: str) -> bool:
    return bool(re.fullmatch(r"\d{11}", ruc.strip()))


def _empty_result(ruc: str) -> dict:
    base = {
        "ruc": ruc, "en_recpo": "No", "en_formalizado": "No",
        "declarante": "Sin Datos", "nro_registro": "Sin Datos",
        "condicion": "Sin Datos", "situacion": "Sin Datos",
        "minero_formalizado": "Sin Datos", "error": None,
    }
    base.update({f: "Sin Datos" for f in FORM_FIELDS})
    return base


def _error_result(ruc: str, msg: str) -> dict:
    return _empty_result(ruc) | {"error": msg}


def _parsear_registro(ruc_data: dict) -> dict:
    ruc = ruc_data.get("ruc", "")
    en_recpo       = "Si" if ruc_data.get("flag_recpo") == 1 else "No"
    en_formalizado = "Si" if ruc_data.get("flag_formalizado") == 1 else "No"

    recpo = ruc_data.get("recpo")
    if recpo and isinstance(recpo, dict):
        declarante   = recpo.get("declarante")   or "Sin Datos"
        nro_registro = recpo.get("nro_registro") or "Sin Datos"
        condicion    = recpo.get("condicion")    or "Sin Datos"
        situacion    = recpo.get("situacion")    or "Sin Datos"
    else:
        declarante = nro_registro = condicion = situacion = "Sin Datos"

    formalizados = ruc_data.get("formalizados")
    if formalizados:
        if isinstance(formalizados, list) and len(formalizados) > 0:
            first = formalizados[0] if isinstance(formalizados[0], dict) else {}
        elif isinstance(formalizados, dict):
            first = formalizados
        else:
            first = {}
    else:
        first = {}

    if first:
        minero_formalizado = first.get("nombre") or "Sin Datos"
        form_extra = {
            f: (str(first[f]) if first.get(f) not in (None, "", 0) else "Sin Datos")
            for f in FORM_FIELDS
        }
        # nro_socios==0 es un valor valido (raro) pero lo dejamos como "0"
        if "nro_socios" in first and first["nro_socios"] is not None:
            form_extra["nro_socios"] = str(first["nro_socios"])
    else:
        minero_formalizado = "Sin Datos"
        form_extra = {f: "Sin Datos" for f in FORM_FIELDS}

    return {
        "ruc": ruc, "en_recpo": en_recpo, "en_formalizado": en_formalizado,
        "declarante": declarante, "nro_registro": nro_registro,
        "condicion": condicion, "situacion": situacion,
        "minero_formalizado": minero_formalizado,
        **form_extra,
        "error": None,
    }


class MinerosBuscador:
    def __init__(self, delay: float = DELAY_API):
        self.base_url = API_MINERIA
        self.delay_between_requests = delay
        self.session = requests.Session()
        self.session.headers.update({"Accept": "application/json"})

    def check_health(self) -> dict:
        try:
            r = self.session.get(API_HEALTH, timeout=5)
            r.raise_for_status()
            return {"status": "ok", "msg": r.text[:120]}
        except Exception as exc:
            return {"status": "error", "msg": str(exc)[:120]}

    def consultar_batch(self, rucs: list) -> list:
        if not rucs:
            return []
        rucs_str = ",".join(r.strip() for r in rucs)
        for intento, timeout in enumerate(TIMEOUTS, start=1):
            try:
                r = self.session.get(self.base_url, params={"rucs": rucs_str}, timeout=timeout)
                r.raise_for_status()
                data = r.json()
                api_map = {item["ruc"]: item for item in data.get("data", [])}
                return [
                    _parsear_registro(api_map[ruc.strip()])
                    if ruc.strip() in api_map
                    else _empty_result(ruc.strip())
                    for ruc in rucs
                ]
            except requests.exceptions.HTTPError as exc:
                codigo = exc.response.status_code if exc.response is not None else "?"
                if intento == 3:
                    return [_error_result(r.strip(), f"HTTP {codigo}") for r in rucs]
                time.sleep(0.05)
            except requests.exceptions.Timeout:
                if intento == 3:
                    return [_error_result(r.strip(), f"Timeout {timeout}s") for r in rucs]
                time.sleep(0.05)
            except requests.exceptions.ConnectionError as exc:
                if intento == 3:
                    return [_error_result(r.strip(), f"Sin conexion: {str(exc)[:60]}") for r in rucs]
                time.sleep(0.05)
            except (ValueError, KeyError) as exc:
                return [_error_result(r.strip(), f"JSON invalido: {str(exc)[:60]}") for r in rucs]
        return [_error_result(r.strip(), "Fallo desconocido") for r in rucs]

    def consultar_ruc(self, ruc: str) -> dict:
        if not validar_ruc(ruc):
            return _error_result(ruc, "RUC invalido (11 digitos)")
        res = self.consultar_batch([ruc])
        return res[0] if res else _error_result(ruc, "Sin respuesta")

    def consultar_masiva(self, rucs: list, on_progress=None, on_log=None) -> list:
        validos   = [r for r in rucs if validar_ruc(r)]
        invalidos = [r for r in rucs if not validar_ruc(r)]
        batches   = [validos[i:i + BATCH_SIZE] for i in range(0, len(validos), BATCH_SIZE)]

        resultados = []
        procesados = 0
        total = len(validos)

        for bidx, batch in enumerate(batches):
            batch_res = self.consultar_batch(batch)
            resultados.extend(batch_res)
            procesados += len(batch)
            if on_progress:
                on_progress(procesados, total)
            if on_log:
                for r in batch_res:
                    on_log(r)
            if bidx < len(batches) - 1:
                time.sleep(self.delay_between_requests)

        for ruc in invalidos:
            res = _error_result(ruc, "RUC invalido")
            resultados.append(res)
            if on_log:
                on_log(res)

        return resultados

    def close(self):
        try:
            self.session.close()
        except Exception:
            pass


def exportar_datos(datos: list, formato: str, ruta: str):
    df = pd.DataFrame([{c: r.get(c, "") or "" for c in COLS_EXPORT} for r in datos])
    fmt = formato.lower()
    if fmt == "xlsx":
        df.to_excel(ruta, index=False, engine="openpyxl")
    elif fmt == "csv":
        df.to_csv(ruta, index=False, encoding="utf-8-sig")
    elif fmt == "txt":
        df.to_csv(ruta, index=False, sep="\t", encoding="utf-8-sig")
    elif fmt == "parquet":
        df.to_parquet(ruta, index=False, engine="pyarrow")
    elif fmt == "html":
        df.to_html(ruta, index=False)
    else:
        raise ValueError(f"Formato desconocido: {formato}")


class MacProgressBar(tk.Canvas):
    def __init__(self, parent, height=12, **kwargs):
        super().__init__(parent, height=height, bg=BG,
                         highlightthickness=1, highlightbackground=FG, **kwargs)
        self._pct = 0.0
        self.bind("<Configure>", lambda e: self._draw())

    def set(self, value: float):
        self._pct = max(0.0, min(100.0, value))
        self._draw()

    def _draw(self):
        self.delete("all")
        w, h = self.winfo_width(), self.winfo_height()
        if w <= 2:
            return
        fw = int((self._pct / 100.0) * (w - 2))
        if fw > 0:
            self.create_rectangle(1, 1, 1 + fw, h - 1, fill=FG, outline="")


def _mac_btn(parent, text, command, inverted=True):
    bg_n, fg_n = (FG, BG) if inverted else (BG, FG)
    b = tk.Label(parent, text=text, bg=bg_n, fg=fg_n, font=FONT_BOLD,
                 cursor="hand2", padx=10, pady=4, relief=tk.FLAT,
                 highlightthickness=1, highlightbackground=FG)
    b._enabled = True

    def _click(e):
        if b._enabled:
            command()

    def _enter(e):
        if b._enabled:
            b.config(bg=BG if inverted else FG, fg=FG if inverted else BG)

    def _leave(e):
        if b._enabled:
            b.config(bg=bg_n, fg=fg_n)

    b.bind("<Button-1>", _click)
    b.bind("<Enter>", _enter)
    b.bind("<Leave>", _leave)
    return b


def _entry(parent, textvariable, width=14, **kwargs):
    return tk.Entry(parent, textvariable=textvariable, width=width, font=FONT,
                    bg=BG, fg=FG, insertbackground=FG, relief=tk.FLAT,
                    highlightthickness=1, highlightbackground=FG, highlightcolor=FG,
                    **kwargs)


def _lbl(parent, text, font=None, bg=BG, fg=FG, **kwargs):
    return tk.Label(parent, text=text, bg=bg, fg=fg, font=font or FONT, **kwargs)


class AppMinerosGUI(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Buscador Mineros Peru")
        self.configure(bg=BG)
        self.resizable(False, False)
        self.buscador: Optional[MinerosBuscador] = None
        self._running = False
        self._resultados: list = []
        self._placeholder_activo = True
        self._tab_btns: dict = {}
        self._panels: dict = {}
        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self._center_window()

    def _center_window(self):
        self.update_idletasks()
        w, h = self.winfo_width(), self.winfo_height()
        x = (self.winfo_screenwidth() - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"+{x}+{y}")

    def _build_ui(self):
        self._build_header()
        self._build_tab_bar()
        self._content = tk.Frame(self, bg=BG, padx=12, pady=10)
        self._content.pack(fill=tk.BOTH)
        for tab_id, builder in [
            ("individual", self._build_panel_individual),
            ("masiva",     self._build_panel_masiva),
            ("tutorial",   self._build_panel_tutorial),
        ]:
            frame = tk.Frame(self._content, bg=BG)
            self._panels[tab_id] = frame
            builder(frame)
        self._show_tab("individual")
        self._build_status_bar()

    def _build_header(self):
        hdr = tk.Frame(self, bg=FG, padx=10, pady=6)
        hdr.pack(fill=tk.X)
        tk.Label(hdr, text="MINEROS PERU (RECPO + FORMALIZADOS)",
                 bg=FG, fg=BG, font=FONT_TITLE).pack(side=tk.LEFT)
        tk.Label(hdr, text="RPAPP_BAHC_RECPO",
                 bg=FG, fg=BG, font=FONT_SMALL).pack(side=tk.RIGHT, pady=2)

    def _build_tab_bar(self):
        bar = tk.Frame(self, bg=FG)
        bar.pack(fill=tk.X)
        for tab_id, label in [
            ("individual", "  INDIVIDUAL  "),
            ("masiva",     "  MASIVA  "),
            ("tutorial",   "  TUTORIAL  "),
        ]:
            btn = tk.Label(bar, text=label, bg=BG, fg=FG,
                           font=FONT_BOLD, cursor="hand2", pady=5)
            btn.pack(side=tk.LEFT)
            btn.bind("<Button-1>", lambda e, t=tab_id: self._show_tab(t))
            self._tab_btns[tab_id] = btn
        tk.Frame(bar, bg=BG).pack(side=tk.LEFT, fill=tk.X, expand=True)

    def _show_tab(self, tab: str):
        for t, frame in self._panels.items():
            (frame.pack if t == tab else frame.pack_forget)(fill=tk.BOTH) \
                if t == tab else frame.pack_forget()
        for t, btn in self._tab_btns.items():
            btn.config(bg=FG if t == tab else BG, fg=BG if t == tab else FG)

    def _build_panel_individual(self, p: tk.Frame):
        row = tk.Frame(p, bg=BG)
        row.pack(fill=tk.X, pady=(0, 6))
        _lbl(row, "RUC:").pack(side=tk.LEFT)
        self._ruc_var = tk.StringVar()
        e = _entry(row, self._ruc_var, width=15)
        e.pack(side=tk.LEFT, padx=(6, 8), ipady=4)
        e.bind("<Return>", lambda ev: self._buscar_individual())
        _mac_btn(row, "BUSCAR", self._buscar_individual, inverted=True).pack(side=tk.LEFT)
        _mac_btn(row, "API?", self._verificar_api_individual, inverted=False).pack(
            side=tk.LEFT, padx=(6, 0))

        self._lbl_err_ind = tk.Label(p, text="", bg=BG, fg=FG,
                                     font=FONT_SMALL, anchor="w")
        self._lbl_err_ind.pack(fill=tk.X, pady=(0, 6))

        # Tabla vertical CAMPO | VALOR
        tbl = tk.Frame(p, bg=BG, highlightthickness=1, highlightbackground=FG)
        tbl.pack(fill=tk.X)

        hdr_row = tk.Frame(tbl, bg=FG)
        hdr_row.pack(fill=tk.X)
        tk.Label(hdr_row, text="CAMPO", bg=FG, fg=BG, font=FONT_BOLD,
                 width=18, anchor="w", padx=6, pady=3).pack(side=tk.LEFT)
        tk.Frame(hdr_row, bg=SEPARADOR, width=1).pack(side=tk.LEFT, fill=tk.Y)
        tk.Label(hdr_row, text="VALOR", bg=FG, fg=BG, font=FONT_BOLD,
                 anchor="w", padx=6, pady=3).pack(side=tk.LEFT, fill=tk.X, expand=True)

        self._res_labels: dict = {}
        for idx, (campo, etiqueta) in enumerate(CAMPOS_ETIQUETAS):
            row_bg = BG if idx % 2 == 0 else SEPARADOR
            dr = tk.Frame(tbl, bg=row_bg)
            dr.pack(fill=tk.X)
            tk.Label(dr, text=etiqueta, bg=row_bg, fg=FG, font=FONT_BOLD,
                     width=18, anchor="w", padx=6, pady=3).pack(side=tk.LEFT)
            tk.Frame(dr, bg=SEPARADOR, width=1).pack(side=tk.LEFT, fill=tk.Y)
            val = tk.Label(dr, text="-", bg=row_bg, fg=FG, font=FONT,
                           anchor="w", padx=6, pady=3)
            val.pack(side=tk.LEFT, fill=tk.X, expand=True)
            self._res_labels[campo] = val

    def _build_panel_masiva(self, p: tk.Frame):
        _lbl(p, "RUCs a consultar (separados por coma o por linea):").pack(anchor="w")

        txt_frame = tk.Frame(p, bg=BG, highlightthickness=1, highlightbackground=FG)
        txt_frame.pack(fill=tk.X, pady=(2, 4))
        self._text_rucs = tk.Text(
            txt_frame, height=6, bg=BG, fg=FG, insertbackground=FG,
            font=FONT, relief=tk.FLAT, wrap=tk.WORD, highlightthickness=0,
        )
        scr = tk.Scrollbar(txt_frame, orient=tk.VERTICAL, command=self._text_rucs.yview,
                           bg=BG, troughcolor=SEPARADOR, relief=tk.FLAT, width=10)
        self._text_rucs.configure(yscrollcommand=scr.set)
        self._text_rucs.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scr.pack(side=tk.RIGHT, fill=tk.Y)
        self._set_placeholder()
        self._text_rucs.bind("<FocusIn>", self._on_focus_in)
        self._text_rucs.bind("<FocusOut>", self._on_focus_out)

        file_row = tk.Frame(p, bg=BG)
        file_row.pack(fill=tk.X, pady=(0, 6))
        _mac_btn(file_row, "CARGAR ARCHIVO (Excel/CSV)", self._cargar_archivo,
                 inverted=False).pack(side=tk.LEFT)
        self._lbl_archivo = tk.Label(file_row, text="", bg=BG, fg=FG,
                                     font=FONT_SMALL, anchor="w")
        self._lbl_archivo.pack(side=tk.LEFT, padx=(8, 0))

        ctrl_row = tk.Frame(p, bg=BG)
        ctrl_row.pack(fill=tk.X, pady=(0, 6))
        _lbl(ctrl_row, "Delay (seg):").pack(side=tk.LEFT)
        self._delay_var = tk.DoubleVar(value=0.10)
        tk.Spinbox(ctrl_row, from_=0.05, to=0.30, increment=0.05,
                   textvariable=self._delay_var, width=5, format="%.2f",
                   bg=BG, fg=FG, insertbackground=FG, relief=tk.FLAT,
                   highlightthickness=1, highlightbackground=FG, font=FONT,
                   buttonbackground=BG).pack(side=tk.LEFT, padx=(6, 12), ipady=2)
        _mac_btn(ctrl_row, "VERIFICAR API", self._verificar_api_masiva,
                 inverted=False).pack(side=tk.LEFT)

        prog_row = tk.Frame(p, bg=BG)
        prog_row.pack(fill=tk.X, pady=(0, 8))
        self._progressbar = MacProgressBar(prog_row, height=14)
        self._progressbar.pack(side=tk.LEFT, fill=tk.X, expand=True)
        self._lbl_pct = tk.Label(prog_row, text="0%", bg=BG, fg=FG,
                                 font=FONT_SMALL, width=5)
        self._lbl_pct.pack(side=tk.LEFT, padx=(6, 0))

        tk.Frame(p, bg=SEPARADOR, height=1).pack(fill=tk.X, pady=(0, 8))

        exp_row = tk.Frame(p, bg=BG)
        exp_row.pack(fill=tk.X, pady=(0, 6))
        _lbl(exp_row, "Formato:").pack(side=tk.LEFT)
        self._formato_var = tk.StringVar(value="xlsx")
        om = tk.OptionMenu(exp_row, self._formato_var, *FORMATOS)
        om.config(bg=BG, fg=FG, font=FONT, relief=tk.FLAT,
                  highlightthickness=1, highlightbackground=FG,
                  activebackground=FG, activeforeground=BG, bd=0)
        om["menu"].config(bg=BG, fg=FG, font=FONT, relief=tk.FLAT, bd=0,
                          activebackground=FG, activeforeground=BG)
        om.pack(side=tk.LEFT, padx=(4, 10))
        _lbl(exp_row, "Nombre:").pack(side=tk.LEFT)
        self._nombre_var = tk.StringVar(
            value=f"consulta_mineros_{date.today().isoformat()}")
        _entry(exp_row, self._nombre_var, width=20).pack(
            side=tk.LEFT, padx=(4, 0), ipady=2)

        btn_row = tk.Frame(p, bg=BG)
        btn_row.pack(fill=tk.X, pady=(4, 0))
        self._btn_iniciar  = _mac_btn(btn_row, "INICIAR",   self._iniciar_masiva,  inverted=True)
        self._btn_iniciar.pack(side=tk.LEFT)
        self._btn_cancelar = _mac_btn(btn_row, "CANCELAR",  self._cancelar,        inverted=False)
        self._btn_cancelar.pack(side=tk.LEFT, padx=(6, 0))
        self._btn_exportar = _mac_btn(btn_row, "EXPORTAR",  self._exportar,        inverted=False)
        self._btn_exportar.pack(side=tk.LEFT, padx=(6, 0))
        self._btn_cancelar._enabled = False
        self._btn_exportar._enabled = False
        self._btn_cancelar.config(cursor="")
        self._btn_exportar.config(cursor="")

        tk.Frame(p, bg=SEPARADOR, height=1).pack(fill=tk.X, pady=(8, 2))
        log_frame = tk.Frame(p, bg=BG, highlightthickness=1, highlightbackground=SEPARADOR)
        log_frame.pack(fill=tk.X)
        self._text_log = tk.Text(
            log_frame, height=4, bg=BG, fg=FG, insertbackground=FG,
            font=FONT_SMALL, relief=tk.FLAT, state=tk.DISABLED,
            wrap=tk.NONE, highlightthickness=0,
        )
        self._text_log.tag_config("ok",    foreground=LOG_OK)
        self._text_log.tag_config("error", foreground=LOG_ERR)
        lsy = tk.Scrollbar(log_frame, orient=tk.VERTICAL,   command=self._text_log.yview,
                           bg=BG, troughcolor=SEPARADOR, relief=tk.FLAT, width=10)
        lsx = tk.Scrollbar(log_frame, orient=tk.HORIZONTAL, command=self._text_log.xview,
                           bg=BG, troughcolor=SEPARADOR, relief=tk.FLAT)
        self._text_log.configure(yscrollcommand=lsy.set, xscrollcommand=lsx.set)
        self._text_log.grid(row=0, column=0, sticky="nsew")
        lsy.grid(row=0, column=1, sticky="ns")
        lsx.grid(row=1, column=0, sticky="ew")
        log_frame.grid_rowconfigure(0, weight=1)
        log_frame.grid_columnconfigure(0, weight=1)

    def _build_panel_tutorial(self, p: tk.Frame):
        texto = (
            "TUTORIAL - BUSCADOR MINEROS PERUANOS (RECPO + Formalizados)\n"
            "\n"
            "Fuente de datos: API REST https://mineros-peru.vercel.app\n"
            "Ventaja: sin navegador, consultas rapidas por lotes de 100 RUC.\n"
            "\n"
            "Consulta Individual:\n"
            "  1. Ingresa RUC de 11 digitos (ej: 20613009630)\n"
            "  2. Haz clic en BUSCAR\n"
            "  3. Resultado: En RECPO=Si/No, En Formalizado=Si/No y detalles\n"
            "\n"
            "Consulta Masiva:\n"
            "  1. Pega multiples RUCs separados por coma o por linea\n"
            "  2. O selecciona archivo Excel/CSV con columna A de RUCs\n"
            "  3. Elige formato de exportacion\n"
            "  4. Haz clic en INICIAR y luego en EXPORTAR\n"
            "\n"
            "Columnas de resultado:\n"
            "  RUC              : identificador tributario\n"
            "  En RECPO         : Si / No\n"
            "  En Formalizado   : Si / No\n"
            "  Declarante       : nombre en RECPO\n"
            "  Nro Registro     : codigo RECPO\n"
            "  Condicion        : tipo de operacion minera\n"
            "  Situacion        : estado del registro\n"
            "  Minero Formalizado: nombre si esta en formalizados\n"
            "\n"
            "RUCs de prueba:\n"
            "  RECPO      : 20613009630  10178863431\n"
            "  Formalizados: 10190686537  10296667868  20482369791\n"
            "\n"
            "Botones utiles:\n"
            "  VERIFICAR API : comprueba si la API responde correctamente\n"
            "  CARGAR ARCHIVO: importa RUCs desde Excel/CSV (columna A)"
        )
        txt = tk.Text(p, height=28, bg=BG, fg=FG, font=FONT, relief=tk.FLAT,
                      wrap=tk.WORD, state=tk.NORMAL,
                      highlightthickness=1, highlightbackground=SEPARADOR,
                      padx=8, pady=6)
        txt.insert("1.0", texto)
        txt.configure(state=tk.DISABLED)
        txt.pack(fill=tk.BOTH)

    def _build_status_bar(self):
        tk.Frame(self, bg=SEPARADOR, height=1).pack(fill=tk.X, side=tk.BOTTOM)
        bar = tk.Frame(self, bg=BG, padx=8, pady=3)
        bar.pack(fill=tk.X, side=tk.BOTTOM)
        self._status_var = tk.StringVar(value="Listo.")
        tk.Label(bar, textvariable=self._status_var, bg=BG, fg=FG,
                 font=FONT_SMALL, anchor="w").pack(fill=tk.X)

    def _status(self, msg: str):
        self.after(0, lambda: self._status_var.set(msg))

    def _log_append(self, texto: str, tag: str = ""):
        def _ins():
            self._text_log.configure(state=tk.NORMAL)
            self._text_log.insert(tk.END, texto + "\n", tag)
            self._text_log.see(tk.END)
            self._text_log.configure(state=tk.DISABLED)
        self.after(0, _ins)

    # ---- Placeholder ----

    def _set_placeholder(self):
        self._text_rucs.delete("1.0", tk.END)
        self._text_rucs.insert("1.0", PLACEHOLDER)
        self._placeholder_activo = True

    def _on_focus_in(self, e):
        if self._placeholder_activo:
            self._text_rucs.delete("1.0", tk.END)
            self._placeholder_activo = False

    def _on_focus_out(self, e):
        if not self._text_rucs.get("1.0", tk.END).strip():
            self._set_placeholder()

    def _get_text_rucs(self) -> str:
        return "" if self._placeholder_activo else self._text_rucs.get("1.0", tk.END)

    def _parse_rucs_texto(self) -> list:
        texto = self._get_text_rucs()
        return [t.strip() for t in re.split(r"[,\s\n]+", texto) if t.strip()]

    # ---- Individual ----

    def _buscar_individual(self):
        ruc = self._ruc_var.get().strip()
        if not validar_ruc(ruc):
            self._lbl_err_ind.config(text="El RUC debe tener exactamente 11 digitos numericos.")
            return
        self._lbl_err_ind.config(text="")
        for campo, _ in CAMPOS_ETIQUETAS:
            self._res_labels[campo].config(text="...")
        self._status(f"Consultando RUC {ruc}...")

        def _worker():
            try:
                if not self.buscador:
                    self.buscador = MinerosBuscador()
                r = self.buscador.consultar_ruc(ruc)
            except Exception as exc:
                r = _error_result(ruc, str(exc))
            self.after(0, lambda: self._mostrar_individual(r))

        threading.Thread(target=_worker, daemon=True).start()

    def _mostrar_individual(self, r: dict):
        if r.get("error"):
            self._lbl_err_ind.config(text=f"Error: {r['error']}")
            for campo, _ in CAMPOS_ETIQUETAS:
                self._res_labels[campo].config(text="-")
        else:
            self._lbl_err_ind.config(text="")
            for campo, _ in CAMPOS_ETIQUETAS:
                self._res_labels[campo].config(text=str(r.get(campo, "Sin Datos") or "Sin Datos"))
        self._status(
            f"RUC {r['ruc']} | RECPO={r.get('en_recpo')} | Form={r.get('en_formalizado')}"
        )

    def _verificar_api_individual(self):
        self._status("Verificando API...")

        def _w():
            if not self.buscador:
                self.buscador = MinerosBuscador()
            est = self.buscador.check_health()
            tag = "ok" if est["status"] == "ok" else "error"
            msg = f"API {est['status'].upper()}: {est['msg']}"
            self.after(0, lambda: self._status(msg))

        threading.Thread(target=_w, daemon=True).start()

    # ---- Masiva ----

    def _cargar_archivo(self):
        ruta = filedialog.askopenfilename(
            filetypes=[("Excel y CSV", "*.xlsx *.xls *.csv"),
                       ("Excel", "*.xlsx *.xls"), ("CSV", "*.csv")],
            title="Seleccionar archivo con RUCs",
        )
        if not ruta:
            return
        try:
            if ruta.lower().endswith((".xlsx", ".xls")):
                df = pd.read_excel(ruta, header=None, dtype=str)
            else:
                df = pd.read_csv(ruta, header=None, dtype=str)
            rucs = df.iloc[:, 0].fillna("").astype(str).str.strip().tolist()
            rucs = [r for r in rucs if r and r.lower() not in ("ruc", "nan")]
            if not rucs:
                messagebox.showwarning("Sin datos", "No se encontraron RUCs en la columna A.")
                return
            self._text_rucs.delete("1.0", tk.END)
            self._text_rucs.insert("1.0", "\n".join(rucs))
            self._placeholder_activo = False
            nombre = ruta.split("/")[-1].split("\\")[-1]
            self._lbl_archivo.config(text=f"{nombre} ({len(rucs)} RUCs)")
            self._status(f"Cargado: {nombre} ({len(rucs)} RUCs)")
        except Exception as exc:
            messagebox.showerror("Error al cargar archivo", str(exc))

    def _verificar_api_masiva(self):
        self._status("Verificando API...")

        def _w():
            if not self.buscador:
                self.buscador = MinerosBuscador()
            est = self.buscador.check_health()
            msg = f"API {est['status'].upper()}: {est['msg']}"
            self.after(0, lambda: self._status(msg))
            self._log_append(msg, "ok" if est["status"] == "ok" else "error")

        threading.Thread(target=_w, daemon=True).start()

    def _iniciar_masiva(self):
        rucs = self._parse_rucs_texto()
        if not rucs:
            messagebox.showwarning("Sin datos", "Ingresa RUCs en el campo de texto o carga un archivo.")
            return

        invalidos = [r for r in rucs if not validar_ruc(r)]
        if invalidos:
            lista = ", ".join(invalidos[:6]) + ("..." if len(invalidos) > 6 else "")
            if not messagebox.askyesno(
                "RUC invalidos",
                f"{len(invalidos)} RUC invalidos seran marcados como error:\n{lista}\n\n"
                "Continuar?",
            ):
                return

        self._resultados = []
        self._running = True
        self._progressbar.set(0)
        self._lbl_pct.config(text="0%")
        self._text_log.configure(state=tk.NORMAL)
        self._text_log.delete("1.0", tk.END)
        self._text_log.configure(state=tk.DISABLED)

        self._btn_iniciar._enabled = False
        self._btn_iniciar.config(cursor="")
        self._btn_cancelar._enabled = True
        self._btn_cancelar.config(cursor="hand2")
        self._btn_exportar._enabled = False
        self._btn_exportar.config(cursor="")

        delay = max(0.05, self._delay_var.get())

        def _log_result(r: dict):
            if r.get("error"):
                self._log_append(
                    f"RUC {r['ruc']}: ERROR - {r['error']}", "error")
            else:
                self._log_append(
                    f"RUC {r['ruc']}: RECPO={r['en_recpo']} | "
                    f"Form={r['en_formalizado']} | {r['declarante']}", "ok")

        def _on_progress(proc, total):
            pct = (proc / total * 100) if total else 0
            self.after(0, lambda p=pct, pr=proc, t=total: (
                self._progressbar.set(p),
                self._lbl_pct.config(text=f"{p:.0f}%"),
                self._status_var.set(f"Procesando {pr}/{t} RUCs..."),
            ))

        def _worker():
            try:
                if not self.buscador:
                    self.buscador = MinerosBuscador(delay=delay)
                else:
                    self.buscador.delay_between_requests = delay

                rucs_trabajo = [r for r in rucs if self._running]
                total_validos = len([r for r in rucs if validar_ruc(r)])

                res = self.buscador.consultar_masiva(
                    rucs,
                    on_progress=_on_progress if total_validos > 0 else None,
                    on_log=lambda r: (self._resultados.append(r), _log_result(r)),
                )
            except Exception as exc:
                self._log_append(f"Error fatal: {exc}", "error")
            finally:
                self._running = False
                self.after(0, self._finalizar_masiva)

        threading.Thread(target=_worker, daemon=True).start()

    def _finalizar_masiva(self):
        self._btn_iniciar._enabled = True
        self._btn_iniciar.config(cursor="hand2")
        self._btn_cancelar._enabled = False
        self._btn_cancelar.config(cursor="")
        if self._resultados:
            self._btn_exportar._enabled = True
            self._btn_exportar.config(cursor="hand2")
        total   = len(self._resultados)
        en_recpo  = sum(1 for r in self._resultados if r.get("en_recpo") == "Si")
        en_form   = sum(1 for r in self._resultados if r.get("en_formalizado") == "Si")
        errores   = sum(1 for r in self._resultados if r.get("error"))
        self._progressbar.set(100)
        self._lbl_pct.config(text="100%")
        self._status(
            f"Completado: {total} RUCs | RECPO={en_recpo} | Form={en_form} | Errores={errores}"
        )

    def _cancelar(self):
        if self._running:
            self._running = False
            self._status("Cancelando...")

    def _exportar(self):
        if not self._resultados:
            messagebox.showwarning("Sin datos", "No hay resultados para exportar.")
            return
        fmt = self._formato_var.get()
        nombre = self._nombre_var.get().strip() or f"consulta_mineros_{date.today().isoformat()}"
        if not nombre.endswith(f".{fmt}"):
            nombre = f"{nombre}.{fmt}"
        ext_map = {
            "xlsx": [("Excel", "*.xlsx")], "csv": [("CSV", "*.csv")],
            "txt":  [("Texto tabulado", "*.txt")],
            "parquet": [("Parquet", "*.parquet")], "html": [("HTML", "*.html")],
        }
        ruta = filedialog.asksaveasfilename(
            defaultextension=f".{fmt}",
            filetypes=ext_map.get(fmt, [("Todos", "*.*")]),
            initialfile=nombre, title="Guardar resultados",
        )
        if not ruta:
            return
        try:
            exportar_datos(self._resultados, fmt, ruta)
            self._status(f"Exportado: {ruta}")
            messagebox.showinfo("Exportacion exitosa", f"Guardado en:\n{ruta}")
        except Exception as exc:
            messagebox.showerror("Error al exportar", str(exc))

    def _on_close(self):
        if self._running:
            if not messagebox.askyesno("En progreso", "Hay una consulta activa. Cerrar?"):
                return
        self._running = False
        if self.buscador:
            self.buscador.close()
        self.destroy()


def main():
    app = AppMinerosGUI()
    app.mainloop()


if __name__ == "__main__":
    main()
