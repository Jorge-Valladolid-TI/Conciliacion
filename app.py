"""
app.py
======
Servidor Flask — Conciliación Bancaria Web.
Compatible con Railway (Linux, sin Excel COM).
"""
import io
import json
import os
import uuid
import zipfile
import threading
import queue
from datetime import datetime

import pandas as pd
from flask import (
    Flask, request, jsonify, send_file,
    render_template, Response, stream_with_context, session
)

from engine import conciliar

# ─────────────────────────────────────────────────────────────────────────────
app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "dev-secret-conciliacion-padova-2026")

# Almacén en memoria de resultados por sesión
_resultados   = {}   # { job_id: {maestro_bytes, libros_actualizados, ...} }
_log_queues   = {}   # { job_id: queue.Queue }

# ─────────────────────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def _leer_config(config_bytes: bytes) -> tuple[list, list]:
    """
    Lee el archivo de configuración y devuelve (empresas, config_rows).
    Intentará leer la hoja 'RUTA LIBROS DE BANCO'.
    """
    try:
        df = pd.read_excel(io.BytesIO(config_bytes), sheet_name="RUTA LIBROS DE BANCO")
    except Exception:
        df = pd.read_excel(io.BytesIO(config_bytes))

    df.columns = df.columns.str.strip()
    if "N° CUENTA" in df.columns:
        df.rename(columns={"N° CUENTA": "N_CUENTA"}, inplace=True)

    empresas    = sorted(df["EMPRESA"].dropna().unique().tolist()) if "EMPRESA" in df.columns else []
    config_rows = df.to_dict("records")
    return empresas, config_rows


# ─────────────────────────────────────────────────────────────────────────────
# RUTAS
# ─────────────────────────────────────────────────────────────────────────────

@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/cargar-config", methods=["POST"])
def cargar_config():
    """Recibe el archivo de configuración y devuelve las empresas disponibles."""
    if "config" not in request.files:
        return jsonify({"error": "No se recibió archivo config"}), 400
    f = request.files["config"]
    try:
        empresas, _ = _leer_config(f.read())
        return jsonify({"empresas": empresas})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/cuentas", methods=["POST"])
def obtener_cuentas():
    """Devuelve las cuentas de la empresa seleccionada."""
    if "config" not in request.files:
        return jsonify({"error": "Falta archivo config"}), 400
    data    = request.form
    empresa = data.get("empresa", "")
    try:
        _, config_rows = _leer_config(request.files["config"].read())
        cuentas = [
            {"cuenta": str(r["N_CUENTA"]), "banco": r.get("BANCO", ""), "moneda": r.get("MONEDA", "")}
            for r in config_rows if r.get("EMPRESA") == empresa
        ]
        return jsonify({"cuentas": cuentas})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/conciliar", methods=["POST"])
def ejecutar_conciliacion():
    """
    Inicia la conciliación en un hilo separado.
    Retorna un job_id para seguir el progreso via SSE.
    """
    try:
        empresa          = request.form.get("empresa", "")
        fecha_inicio_str = request.form.get("fecha_inicio", "")
        fecha_fin_str    = request.form.get("fecha_fin", "")

        if not empresa or not fecha_inicio_str or not fecha_fin_str:
            return jsonify({"error": "Faltan parámetros"}), 400

        # Leer config
        config_file = request.files.get("config")
        if not config_file:
            return jsonify({"error": "Falta archivo de configuración"}), 400
        _, config_rows = _leer_config(config_file.read())

        # Leer maestro
        maestro_file = request.files.get("maestro")
        if not maestro_file:
            return jsonify({"error": "Falta Cuadro de Bancos (maestro)"}), 400
        maestro_bytes = maestro_file.read()

        # Leer libros de bancos por cuenta
        libros = {}
        for key, f in request.files.items():
            if key.startswith("libro_"):
                cuenta = key[6:]  # quitar prefijo "libro_"
                libros[cuenta] = f.read()

        # Iniciar job
        job_id = str(uuid.uuid4())
        q      = queue.Queue()
        _log_queues[job_id] = q

        def _run():
            def log_fn(msg, tag=""):
                ts = datetime.now().strftime("%H:%M:%S")
                q.put({"ts": ts, "msg": msg, "tag": tag})

            resultado = conciliar(
                empresa          = empresa,
                fecha_inicio_str = fecha_inicio_str,
                fecha_fin_str    = fecha_fin_str,
                maestro_bytes    = maestro_bytes,
                libros           = libros,
                config_rows      = config_rows,
                log_fn           = log_fn,
            )
            _resultados[job_id] = resultado
            q.put(None)  # Señal de fin

        threading.Thread(target=_run, daemon=True).start()
        return jsonify({"job_id": job_id})

    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/log/<job_id>")
def log_stream(job_id):
    """Server-Sent Events: streaming del log en tiempo real."""
    def generate():
        q = _log_queues.get(job_id)
        if not q:
            yield "data: {\"error\": \"Job no encontrado\"}\n\n"
            return
        while True:
            item = q.get()
            if item is None:
                resultado = _resultados.get(job_id, {})
                payload = json.dumps({
                    "done": True,
                    "success":    resultado.get("success", False),
                    "resultados": resultado.get("resultados", {}),
                    "error":      resultado.get("error"),
                })
                yield f"data: {payload}\n\n"
                break
            yield f"data: {json.dumps(item)}\n\n"

    return Response(
        stream_with_context(generate()),
        mimetype="text/event-stream",
        headers={
            "Cache-Control": "no-cache",
            "X-Accel-Buffering": "no",
        },
    )


@app.route("/api/descargar/<job_id>")
def descargar_resultados(job_id):
    """Descarga un ZIP con el maestro actualizado y los libros de bancos."""
    resultado = _resultados.get(job_id)
    if not resultado or not resultado.get("success"):
        return jsonify({"error": "No hay resultados disponibles"}), 404

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        # Maestro
        mb = resultado.get("maestro_bytes")
        if mb:
            zf.writestr("Cuadro_de_Bancos_ACTUALIZADO.xlsm", mb)

        # Libros
        for cuenta, lb in resultado.get("libros_actualizados", {}).items():
            zf.writestr(f"LIBRO_BANCOS_{cuenta}_ACTUALIZADO.xlsm", lb)

    buf.seek(0)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    return send_file(
        buf,
        as_attachment=True,
        download_name=f"Conciliacion_{ts}.zip",
        mimetype="application/zip",
    )


# ─────────────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=False)
