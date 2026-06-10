"""
Buscador de registros mineros peruanos (RECPO + Mineros Formalizados) - Modo Consola
API: https://mineros-peru.vercel.app
Uso: python consulta_mineros_console.py [opciones]
"""

import argparse
import csv
import json
import re
import sys
import time
from typing import Optional

import pandas as pd
import requests

API_MINERIA = "https://mineros-peru.vercel.app/api/mineria"
API_HEALTH  = "https://mineros-peru.vercel.app/api/health"

BATCH_SIZE   = 100
DELAY_API    = 0.1
TIMEOUTS     = [5, 10, 15]

COLS_SALIDA = [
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


def validar_ruc(ruc: str) -> bool:
    return bool(re.fullmatch(r"\d{11}", ruc.strip()))


def _empty_result(ruc: str) -> dict:
    base = {
        "ruc": ruc,
        "en_recpo": "No",
        "en_formalizado": "No",
        "declarante": "Sin Datos",
        "nro_registro": "Sin Datos",
        "condicion": "Sin Datos",
        "situacion": "Sin Datos",
        "minero_formalizado": "Sin Datos",
        "error": None,
    }
    base.update({f: "Sin Datos" for f in FORM_FIELDS})
    return base


def _error_result(ruc: str, msg: str) -> dict:
    return _empty_result(ruc) | {"error": msg}


def _parsear_registro(ruc_data: dict) -> dict:
    """Normaliza un elemento del array data[] de la API al formato estandar."""
    ruc = ruc_data.get("ruc", "")

    en_recpo        = "Si" if ruc_data.get("flag_recpo") == 1 else "No"
    en_formalizado  = "Si" if ruc_data.get("flag_formalizado") == 1 else "No"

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
        if "nro_socios" in first and first["nro_socios"] is not None:
            form_extra["nro_socios"] = str(first["nro_socios"])
    else:
        minero_formalizado = "Sin Datos"
        form_extra = {f: "Sin Datos" for f in FORM_FIELDS}

    return {
        "ruc": ruc,
        "en_recpo": en_recpo,
        "en_formalizado": en_formalizado,
        "declarante": declarante,
        "nro_registro": nro_registro,
        "condicion": condicion,
        "situacion": situacion,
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
        """Verifica el estado de la API. Retorna {"status": "ok"/"error", "msg": ...}"""
        try:
            r = self.session.get(API_HEALTH, timeout=5)
            r.raise_for_status()
            return {"status": "ok", "msg": r.text[:120]}
        except Exception as exc:
            return {"status": "error", "msg": str(exc)[:120]}

    def consultar_batch(self, rucs: list) -> list:
        """Consulta hasta 100 RUCs en un solo request a la API."""
        if not rucs:
            return []

        rucs_str = ",".join(r.strip() for r in rucs)

        for intento, timeout in enumerate(TIMEOUTS, start=1):
            try:
                r = self.session.get(
                    self.base_url,
                    params={"rucs": rucs_str},
                    timeout=timeout,
                )
                r.raise_for_status()
                data = r.json()
                api_map = {item["ruc"]: item for item in data.get("data", [])}

                resultados = []
                for ruc in rucs:
                    ruc_s = ruc.strip()
                    if ruc_s in api_map:
                        resultados.append(_parsear_registro(api_map[ruc_s]))
                    else:
                        resultados.append(_empty_result(ruc_s))
                return resultados

            except requests.exceptions.HTTPError as exc:
                codigo = exc.response.status_code if exc.response is not None else "?"
                if intento == 3:
                    return [_error_result(r.strip(), f"HTTP {codigo}") for r in rucs]
                time.sleep(0.05)

            except requests.exceptions.Timeout:
                if intento == 3:
                    return [_error_result(r.strip(), f"Timeout tras {timeout}s") for r in rucs]
                time.sleep(0.05)

            except requests.exceptions.ConnectionError as exc:
                if intento == 3:
                    return [_error_result(r.strip(), f"Conexion: {str(exc)[:80]}") for r in rucs]
                time.sleep(0.05)

            except (ValueError, KeyError) as exc:
                return [_error_result(r.strip(), f"JSON invalido: {str(exc)[:60]}") for r in rucs]

        return [_error_result(r.strip(), "Fallo desconocido") for r in rucs]

    def consultar_ruc(self, ruc: str) -> dict:
        """Consulta un RUC individual."""
        if not validar_ruc(ruc):
            return _error_result(ruc, "RUC invalido (11 digitos)")
        resultados = self.consultar_batch([ruc])
        return resultados[0] if resultados else _error_result(ruc, "Sin respuesta")

    def consultar_masiva(
        self,
        rucs: list,
        verbose: bool = True,
        on_progress=None,
        on_log=None,
    ) -> list:
        """Divide en batches de 100, delay 0.1s entre batches."""
        rucs_validos  = [r for r in rucs if validar_ruc(r)]
        rucs_invalidos = [(r, "RUC invalido") for r in rucs if not validar_ruc(r)]

        batches = [
            rucs_validos[i:i + BATCH_SIZE]
            for i in range(0, len(rucs_validos), BATCH_SIZE)
        ]

        resultados = []
        total = len(rucs)
        procesados = 0

        # Primero insertar los invalidos en orden de aparicion original
        ruc_invalido_set = {r for r, _ in rucs_invalidos}

        for batch_idx, batch in enumerate(batches):
            batch_res = self.consultar_batch(batch)
            resultados.extend(batch_res)
            procesados += len(batch)

            if verbose:
                for res in batch_res:
                    ruc = res["ruc"]
                    if res.get("error"):
                        print(f"[ERROR] {ruc}: {res['error']}", file=sys.stderr)
                    else:
                        print(
                            f"[OK]    {ruc} | RECPO={res['en_recpo']} "
                            f"| Form={res['en_formalizado']} | {res['declarante']}"
                        )

            if on_log:
                for res in batch_res:
                    on_log(res)

            if on_progress:
                on_progress(procesados, total)

            if batch_idx < len(batches) - 1:
                time.sleep(self.delay_between_requests)

        # Agregar invalidos al final
        for ruc, msg in rucs_invalidos:
            res = _error_result(ruc, msg)
            resultados.append(res)
            if verbose:
                print(f"[ERROR] {ruc}: {msg}", file=sys.stderr)
            if on_log:
                on_log(res)

        return resultados

    def exportar(self, datos: list, formato: str, ruta: str):
        df = pd.DataFrame([{c: r.get(c, "") or "" for c in COLS_SALIDA} for r in datos])
        fmt = formato.lower().lstrip(".")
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
            raise ValueError(f"Formato no soportado: {formato}")

    def close(self):
        try:
            self.session.close()
        except Exception:
            pass


def _leer_rucs_de_archivo(ruta: str) -> list:
    if ruta.lower().endswith((".xlsx", ".xls")):
        df = pd.read_excel(ruta, header=0, dtype=str)
    else:
        df = pd.read_csv(ruta, header=0, dtype=str)
    col = df.iloc[:, 0].fillna("").astype(str).str.strip()
    return [v for v in col if v]


def _leer_rucs_de_texto(texto: str) -> list:
    rucs = []
    for token in re.split(r"[,\s\n]+", texto):
        token = token.strip()
        if token:
            rucs.append(token)
    return rucs


def main():
    parser = argparse.ArgumentParser(
        description="Buscador de registros mineros peruanos (RECPO + Formalizados)"
    )
    parser.add_argument("rucs", nargs="*", help="RUC(s) directamente como argumentos")
    parser.add_argument(
        "-f", "--archivo", metavar="ARCHIVO",
        help="Archivo CSV/Excel con columna A de RUCs",
    )
    parser.add_argument(
        "-o", "--salida", metavar="SALIDA",
        help="Archivo de salida (ej: resultados.xlsx)",
    )
    parser.add_argument(
        "--formato",
        choices=["xlsx", "csv", "txt", "parquet", "html"],
        default="csv",
    )
    parser.add_argument(
        "--delay", type=float, default=DELAY_API, metavar="SEG",
        help=f"Pausa entre requests batch (default: {DELAY_API})",
    )
    parser.add_argument(
        "--json", action="store_true", dest="salida_json",
        help="Imprimir resultados en JSON (stdout)",
    )
    parser.add_argument(
        "--health", action="store_true",
        help="Verificar estado de la API y salir",
    )
    parser.add_argument(
        "--batch-size", type=int, default=BATCH_SIZE, metavar="N",
        help=f"RUCs por request (default: {BATCH_SIZE}, max recomendado: 100)",
    )

    args = parser.parse_args()

    buscador = MinerosBuscador(delay=max(0.05, args.delay))

    if args.health:
        estado = buscador.check_health()
        print(f"API status: {estado['status']}")
        print(f"Respuesta: {estado['msg']}")
        buscador.close()
        sys.exit(0 if estado["status"] == "ok" else 1)

    rucs_input = list(args.rucs) if args.rucs else []

    if args.archivo:
        rucs_input.extend(_leer_rucs_de_archivo(args.archivo))

    if not rucs_input:
        print("Ingrese RUC(s) separados por coma o Enter. ENTER vacio para terminar:", file=sys.stderr)
        while True:
            try:
                linea = input().strip()
            except EOFError:
                break
            if not linea:
                break
            rucs_input.extend(_leer_rucs_de_texto(linea))

    if not rucs_input:
        print("No se proporcionaron RUC.", file=sys.stderr)
        buscador.close()
        sys.exit(1)

    try:
        if len(rucs_input) == 1:
            resultados = [buscador.consultar_ruc(rucs_input[0])]
        else:
            resultados = buscador.consultar_masiva(rucs_input, verbose=not args.salida_json)
    finally:
        buscador.close()

    if args.salida_json:
        print(json.dumps(resultados, ensure_ascii=False, indent=2))
    elif args.salida:
        tmp = MinerosBuscador.__new__(MinerosBuscador)
        MinerosBuscador.exportar(tmp, resultados, args.formato, args.salida)
        print(f"Exportado: {args.salida}", file=sys.stderr)
    else:
        writer = csv.DictWriter(sys.stdout, fieldnames=COLS_SALIDA, extrasaction="ignore")
        writer.writeheader()
        for r in resultados:
            writer.writerow({k: r.get(k, "") or "" for k in COLS_SALIDA})


if __name__ == "__main__":
    main()
