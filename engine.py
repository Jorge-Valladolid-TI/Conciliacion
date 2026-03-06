"""
engine.py
=========
Motor de conciliación bancaria — versión web.
No depende de win32com ni tkinter. Usa openpyxl para leer/escribir Excel.
"""
import io
import copy
import logging
from datetime import datetime, date

import pandas as pd
import numpy as np
import openpyxl

logger = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _safe_date(val):
    """Convierte cualquier valor de celda a datetime naive o NaT."""
    if val is None:
        return pd.NaT
    if isinstance(val, (datetime, date)):
        dt = pd.Timestamp(val)
        try:
            return dt.tz_localize(None)
        except Exception:
            return dt.replace(tzinfo=None)
    try:
        return pd.to_datetime(val, dayfirst=True, errors="coerce")
    except Exception:
        return pd.NaT


def _limpiar_fechas(df, col):
    """Limpia la columna de fecha de un DataFrame de forma segura."""
    df[col] = pd.to_datetime(df[col], errors="coerce")
    try:
        df[col] = df[col].dt.tz_localize(None)
    except Exception:
        df[col] = df[col].apply(
            lambda x: x.replace(tzinfo=None)
            if hasattr(x, "replace") and x is not pd.NaT
            else x
        )
    return df


def _wb_to_bytes(wb: openpyxl.Workbook) -> bytes:
    """Serializa un workbook openpyxl a bytes."""
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()


# ─────────────────────────────────────────────────────────────────────────────
# LEER LIBRO DE BANCOS (destino)  con openpyxl
# ─────────────────────────────────────────────────────────────────────────────

def _leer_libro_bancos(libro_bytes: bytes, cuenta: str):
    """
    Abre el libro de bancos (xlsm/xlsx) y devuelve (wb, ws, data).
    data: lista de listas (todas las filas, 9 columnas mínimo).
    """
    wb = openpyxl.load_workbook(
        io.BytesIO(libro_bytes), keep_vba=True, data_only=True
    )
    try:
        ws = wb[cuenta]
    except KeyError:
        # Intentar coincidencia parcial
        coincidencias = [s for s in wb.sheetnames if cuenta in s or s in cuenta]
        if not coincidencias:
            raise ValueError(f"Hoja '{cuenta}' no encontrada. Hojas: {wb.sheetnames}")
        ws = wb[coincidencias[0]]

    data = []
    for row in ws.iter_rows(values_only=True):
        fila = list(row[:9])
        while len(fila) < 9:
            fila.append(None)
        data.append(fila)

    return wb, ws, data


def _escribir_libro_bancos(wb, ws, processed_data: list) -> bytes:
    """Escribe processed_data en ws y devuelve el workbook como bytes."""
    for r_idx, fila in enumerate(processed_data, start=1):
        for c_idx, val in enumerate(fila[:9], start=1):
            ws.cell(row=r_idx, column=c_idx, value=val)
    return _wb_to_bytes(wb)


# ─────────────────────────────────────────────────────────────────────────────
# ACTUALIZAR MAESTRO (Cuadro de Bancos)
# ─────────────────────────────────────────────────────────────────────────────

def _actualizar_maestro(
    maestro_bytes: bytes,
    col_idx_conciliado: int,
    maestro_filt,
    filas_conciliadas: set,
) -> tuple[bytes, int, int]:
    """
    Actualiza la columna CONCILIADO en el Cuadro de Bancos.
    Devuelve (bytes_actualizado, cnt_si, cnt_no).
    """
    wb = openpyxl.load_workbook(io.BytesIO(maestro_bytes), keep_vba=True)

    # Intentar hoja HISTORICO
    if "HISTORICO" in wb.sheetnames:
        ws = wb["HISTORICO"]
    elif "Historico" in wb.sheetnames:
        ws = wb["Historico"]
    else:
        ws = wb.active

    col_excel = col_idx_conciliado + 1  # openpyxl es 1-indexed

    cnt_si = 0
    cnt_no = 0

    for pidx in maestro_filt.index:
        excel_row = pidx + 2  # +1 encabezado, +1 porque índice pandas empieza en 0
        cell = ws.cell(row=excel_row, column=col_excel)
        val_actual = str(cell.value or "").strip().upper()
        if val_actual == "SI":
            continue  # No sobreescribir lo que ya está conciliado
        status = "SI" if pidx in filas_conciliadas else "NO"
        cell.value = status
        if status == "SI":
            cnt_si += 1
        else:
            cnt_no += 1

    return _wb_to_bytes(wb), cnt_si, cnt_no


# ─────────────────────────────────────────────────────────────────────────────
# MOTOR PRINCIPAL DE CONCILIACIÓN
# ─────────────────────────────────────────────────────────────────────────────

def conciliar(
    *,
    empresa: str,
    fecha_inicio_str: str,
    fecha_fin_str: str,
    maestro_bytes: bytes,
    libros: dict,          # { cuenta: bytes_del_libro }
    config_rows: list,     # [ {N_CUENTA, RUTA, MONEDA, BANCO, EMPRESA}, ... ]
    log_fn=None,           # callable(msg, tag) opcional
) -> dict:
    """
    Ejecuta la conciliación completa para la empresa indicada.

    Retorna:
    {
        "success": True/False,
        "log": [...mensajes...],
        "resultados": {
            "total_normal": int,
            "total_masivo": int,
            "total_si": int,
            "total_no": int,
        },
        "maestro_bytes": bytes,              # Cuadro de Bancos actualizado
        "libros_actualizados": { cuenta: bytes },  # Libros de bancos actualizados
        "error": str | None,
    }
    """
    log_msgs = []

    def log(msg, tag=""):
        log_msgs.append({"msg": msg, "tag": tag})
        if log_fn:
            log_fn(msg, tag)
        logger.info(msg)

    try:
        # Parsear fechas
        fecha_inicio = pd.to_datetime(fecha_inicio_str, dayfirst=True).tz_localize(None)
        fecha_fin    = pd.to_datetime(fecha_fin_str,    dayfirst=True).tz_localize(None)

        # Filtrar cuentas de la empresa
        cuentas_empresa = [r for r in config_rows if r.get("EMPRESA") == empresa]
        if not cuentas_empresa:
            return {"success": False, "error": f"No hay cuentas para '{empresa}'", "log": log_msgs}

        cuentas_str = ", ".join(str(r["N_CUENTA"]) for r in cuentas_empresa)
        log(f"📌 Cuentas detectadas: {cuentas_str}", "info")

        # ── Cargar maestro una sola vez ──────────────────────────────────────
        log("📂 Cargando Cuadro de Bancos…", "info")
        df_maestro_full = pd.read_excel(io.BytesIO(maestro_bytes), sheet_name="HISTORICO")
        df_maestro_full.columns = df_maestro_full.columns.str.strip()
        df_maestro_full = _limpiar_fechas(df_maestro_full, "FECHA_PAGO")

        # Columna CONCILIADO
        col_idx_conciliado = 44
        col_conciliado_name = "CONCILIADO"
        for ci, cname in enumerate(df_maestro_full.columns):
            if str(cname).strip().upper() == "CONCILIADO":
                col_idx_conciliado = ci
                col_conciliado_name = cname
                break

        # Acumuladores
        total_normal = 0
        total_masivo = 0
        total_si     = 0
        total_no     = 0
        libros_actualizados = {}
        maestro_bytes_actual = maestro_bytes  # irá acumulando los cambios

        for row_cfg in cuentas_empresa:
            cuenta  = str(row_cfg["N_CUENTA"])
            moneda  = str(row_cfg.get("MONEDA", "MN"))
            banco   = str(row_cfg.get("BANCO", "GENERICO"))

            log(f"\n─── Conciliando {cuenta} ({banco} / {moneda}) ───", "info")

            libro_bytes = libros.get(cuenta)
            if not libro_bytes:
                log(f"⚠ Libro de bancos para '{cuenta}' no subido. Saltando.", "warn")
                continue

            # Filtrar maestro para esta cuenta y rango de fechas
            df_maestro = df_maestro_full.copy()
            col_fecha   = "FECHA_PAGO"
            col_razon   = "RAZON SOCIAL"
            col_detalle = "DESCRIPCION"
            col_proyecto = "PROYECTO"

            missing = [c for c in [col_fecha, col_razon, col_detalle]
                       if c not in df_maestro.columns]
            if missing:
                log(f"❌ Faltan columnas en maestro: {missing}", "err")
                continue

            has_proyecto = col_proyecto in df_maestro.columns

            cuenta_norm = cuenta.replace("-", "").replace(" ", "").strip()
            df_maestro["N_CUENTA_NORM"] = (
                df_maestro["N_CUENTA"].astype(str)
                .str.replace("-", "").str.replace(" ", "").str.strip()
            )

            maestro_filt = df_maestro[
                (df_maestro[col_fecha] >= fecha_inicio) &
                (df_maestro[col_fecha] <= fecha_fin)    &
                (df_maestro["N_CUENTA_NORM"] == cuenta_norm)
            ]

            if maestro_filt.empty:
                log(f"ℹ️ Sin pagos para {cuenta} en el rango. Saltando.", "info")
                continue

            # Filtrar solo los que no están conciliados
            if col_conciliado_name in maestro_filt.columns:
                cond = (maestro_filt[col_conciliado_name]
                        .astype(str).str.strip().str.upper() != "SI")
                maestro_filt = maestro_filt[cond].copy()

            if maestro_filt.empty:
                log(f"ℹ️ Todos los pagos de {cuenta} ya están conciliados.", "info")
                continue

            # Separar normales y masivos
            col_monto   = "PAGO SOLES" if moneda == "MN" else "PAGO DOLARES"
            col_ind_mas = "MODALIDAD"
            col_cheque  = "N° CHEQUE/TRANSF"
            df_masivos  = pd.DataFrame()
            df_normal   = maestro_filt.copy()

            if col_ind_mas in maestro_filt.columns and col_cheque in maestro_filt.columns:
                mask = (maestro_filt[col_ind_mas].astype(str)
                        .str.strip().str.upper() == "MASIVO")
                df_masivos = maestro_filt[mask].copy()
                df_normal  = maestro_filt[~mask].copy()

            if df_normal.empty and df_masivos.empty:
                log(f"ℹ️ Sin movimientos pendientes para {cuenta}.", "info")
                continue

            resumen_masivos = pd.DataFrame()
            if not df_masivos.empty:
                resumen_masivos = (
                    df_masivos.groupby([col_fecha, col_cheque])[col_monto]
                    .sum().reset_index()
                )

            log(f"📊 {len(df_normal)} normales · {len(resumen_masivos)} masivos", "info")

            # ── Leer libro de bancos ─────────────────────────────────────────
            try:
                wb, ws, data = _leer_libro_bancos(libro_bytes, cuenta)
            except Exception as e:
                log(f"❌ No se pudo abrir libro de {cuenta}: {e}", "err")
                continue

            log(f"📋 Hoja '{cuenta}' — {len(data)} filas", "info")

            # Índices de columnas (0-based dentro de la lista)
            COL_FECHA   = 0
            COL_RAZON   = 1
            COL_CC      = 2
            COL_DETALLE = 3
            COL_OP      = 4
            COL_MONTO   = 8

            cnt_normal = 0
            cnt_masivo = 0
            filas_conciliadas = set()
            processed_data = list(data[:2])

            i = 2
            while i < len(data):
                fila_actual = list(data[i])
                raw_fecha   = fila_actual[COL_FECHA]
                val_op      = fila_actual[COL_OP]
                raw_monto   = fila_actual[COL_MONTO]

                if not raw_fecha:
                    processed_data.append(fila_actual)
                    i += 1
                    continue

                fecha_fila = _safe_date(raw_fecha)
                if (pd.isna(fecha_fila) or
                        not (fecha_inicio <= fecha_fila <= fecha_fin) or
                        str(val_op).strip().upper() != "T"):
                    processed_data.append(fila_actual)
                    i += 1
                    continue

                monto_fila = round(float(raw_monto or 0), 2)

                # Masivos
                found_mas = False
                if not resumen_masivos.empty:
                    mc = resumen_masivos[
                        (resumen_masivos[col_fecha] == fecha_fila) &
                        (resumen_masivos[col_monto].round(2) == monto_fila)
                    ]
                    # Split para BBVA
                    if mc.empty and banco.upper() == "BBVA" and i > 2:
                        prev_row = data[i - 1]
                        prev_fecha = _safe_date(prev_row[COL_FECHA])
                        if (prev_fecha == fecha_fila and
                                str(prev_row[COL_OP]).strip().upper() == "T" and
                                prev_row[COL_MONTO]):
                            suma = round(monto_fila + float(prev_row[COL_MONTO]), 2)
                            mc = resumen_masivos[
                                (resumen_masivos[col_fecha] == fecha_fila) &
                                (resumen_masivos[col_monto].round(2) == suma)
                            ]
                            if not mc.empty:
                                prev_data_row = processed_data.pop()
                                prev_data_row[COL_OP] = "X"
                                processed_data.append(prev_data_row)
                                monto_fila = suma

                    if not mc.empty:
                        found_mas  = True
                        n_ch       = mc.iloc[0][col_cheque]
                        subp       = df_masivos[
                            (df_masivos[col_cheque] == n_ch) &
                            (df_masivos[col_fecha]  == fecha_fila)
                        ]
                        cnt_masivo += 1
                        for idx_m in subp.index:
                            filas_conciliadas.add(idx_m)
                        fila_actual[COL_OP] = "X"
                        processed_data.append(fila_actual)
                        for _, sp in subp.iterrows():
                            nf = [None] * 9
                            nf[COL_FECHA]   = raw_fecha
                            nf[COL_OP]      = "T"
                            nf[COL_RAZON]   = sp[col_razon]
                            nf[COL_DETALLE] = sp[col_detalle]
                            nf[COL_MONTO]   = sp[col_monto]
                            if has_proyecto:
                                nf[COL_CC] = sp[col_proyecto]
                            processed_data.append(nf)
                        i += 1
                        continue

                # Normal
                if not found_mas:
                    mn = df_normal[
                        (df_normal[col_fecha] == fecha_fila) &
                        (df_normal[col_monto].round(2) == monto_fila)
                    ]
                    if not mn.empty:
                        fila_actual[COL_RAZON]   = mn.iloc[0][col_razon]
                        fila_actual[COL_DETALLE] = mn.iloc[0][col_detalle]
                        if has_proyecto:
                            fila_actual[COL_CC] = mn.iloc[0][col_proyecto]
                        cnt_normal += 1
                        filas_conciliadas.add(mn.index[0])

                processed_data.append(fila_actual)
                i += 1

            # Escribir libro actualizado
            libro_actualizado = _escribir_libro_bancos(wb, ws, processed_data)
            libros_actualizados[cuenta] = libro_actualizado

            # Actualizar maestro acumulativo
            maestro_bytes_actual, si_cnt, no_cnt = _actualizar_maestro(
                maestro_bytes_actual, col_idx_conciliado, maestro_filt, filas_conciliadas
            )

            log(
                f"✔ {cuenta}: {cnt_normal} normales · {cnt_masivo} masivos "
                f"(SI: {si_cnt} · NO: {no_cnt})",
                "ok"
            )
            total_normal += cnt_normal
            total_masivo += cnt_masivo
            total_si     += si_cnt
            total_no     += no_cnt

        log(
            f"\n✅ COMPLETADO — Normales: {total_normal} · Masivos: {total_masivo} "
            f"| SI: {total_si} · NO: {total_no}",
            "ok"
        )
        return {
            "success": True,
            "log": log_msgs,
            "resultados": {
                "total_normal": total_normal,
                "total_masivo": total_masivo,
                "total_si":    total_si,
                "total_no":    total_no,
            },
            "maestro_bytes": maestro_bytes_actual,
            "libros_actualizados": libros_actualizados,
            "error": None,
        }

    except Exception as exc:
        log(f"❌ Error crítico: {exc}", "err")
        logger.exception("Error en conciliar()")
        return {
            "success": False,
            "log": log_msgs,
            "error": str(exc),
            "maestro_bytes": maestro_bytes,
            "libros_actualizados": {},
        }
