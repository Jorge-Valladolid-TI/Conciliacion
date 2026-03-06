/* app.js — Conciliación Bancaria Web UI logic */

// ─── State ────────────────────────────────────────────────────────────────────
const state = {
    configFile: null,
    maestroFile: null,
    empresa: null,
    cuentas: [],    // [{ cuenta, banco, moneda }]
    libros: {},    // { cuenta: File }
    jobId: null,
};

// ─── Helpers ─────────────────────────────────────────────────────────────────
const $ = id => document.getElementById(id);

function setStatus(text, type = "ok") {
    $("status-badge").textContent = text;
    const dot = document.querySelector(".badge-dot");
    dot.className = "badge-dot " + (type === "busy" ? "busy" : type === "error" ? "error" : "");
}

function addLog(ts, msg, tag) {
    const area = $("log-area");
    const placeholder = area.querySelector(".log-muted");
    if (placeholder) placeholder.remove();

    const div = document.createElement("div");
    div.className = `log-line log-${tag || ""}`;
    div.innerHTML = `<span class="log-ts">[${ts || now()}]</span><span class="log-msg">${escape(msg)}</span>`;
    area.appendChild(div);
    area.scrollTop = area.scrollHeight;
}

function escape(s) {
    return String(s)
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;");
}

function now() {
    return new Date().toLocaleTimeString("es-PE", { hour: "2-digit", minute: "2-digit", second: "2-digit" });
}

// ─── Dropzones genéricos ─────────────────────────────────────────────────────
function initDropzone(dzId, fileId, onFileReady) {
    const dz = $(dzId);
    const inp = $(fileId);

    dz.addEventListener("click", () => inp.click());
    dz.addEventListener("dragover", e => { e.preventDefault(); dz.classList.add("dragover"); });
    dz.addEventListener("dragleave", () => dz.classList.remove("dragover"));
    dz.addEventListener("drop", e => {
        e.preventDefault();
        dz.classList.remove("dragover");
        const files = e.dataTransfer.files;
        if (files.length) { inp.files = files; handleFile(files[0]); }
    });
    inp.addEventListener("change", () => { if (inp.files[0]) handleFile(inp.files[0]); });

    function handleFile(file) {
        dz.classList.add("loaded");
        dz.querySelector(".dz-icon").textContent = "✅";
        dz.querySelector(".dz-text").innerHTML = `<strong>${escape(file.name)}</strong>`;
        onFileReady(file);
    }
}

// ─── STEP 1: Configuración ────────────────────────────────────────────────────
initDropzone("dz-config", "file-config", async (file) => {
    state.configFile = file;
    setStatus("Cargando config…", "busy");

    const fd = new FormData();
    fd.append("config", file);

    try {
        const res = await fetch("/api/cargar-config", { method: "POST", body: fd });
        const data = await res.json();
        if (data.error) throw new Error(data.error);

        const sel = $("sel-empresa");
        sel.innerHTML = '<option value="">— Selecciona empresa —</option>';
        data.empresas.forEach(e => {
            const opt = document.createElement("option");
            opt.value = opt.textContent = e;
            sel.appendChild(opt);
        });
        sel.disabled = false;

        const chip = $("config-loaded");
        chip.innerHTML = `<span class="chip green">✔ ${data.empresas.length} empresas</span>`;
        chip.hidden = false;

        setStatus("Config cargado", "ok");
    } catch (err) {
        addLog(now(), `Error cargando config: ${err.message}`, "err");
        setStatus("Error", "error");
    }
});

// ─── STEP 2: Maestro ─────────────────────────────────────────────────────────
initDropzone("dz-maestro", "file-maestro", (file) => {
    state.maestroFile = file;
    const chip = $("maestro-loaded");
    chip.innerHTML = `<span class="chip green">✔ ${escape(file.name)}</span>`;
    chip.hidden = false;
    checkReady();
});

// ─── STEP 3: Empresa ─────────────────────────────────────────────────────────
$("sel-empresa").addEventListener("change", async function () {
    const empresa = this.value;
    state.empresa = empresa;
    if (!empresa || !state.configFile) return;

    $("step-libros").hidden = true;
    $("btn-conciliar").disabled = true;

    const fd = new FormData();
    fd.append("config", state.configFile);
    fd.append("empresa", empresa);

    try {
        const res = await fetch("/api/cuentas", { method: "POST", body: fd });
        const data = await res.json();
        if (data.error) throw new Error(data.error);

        state.cuentas = data.cuentas;
        state.libros = {};
        renderLibros(data.cuentas);
        $("step-libros").hidden = false;
    } catch (err) {
        addLog(now(), `Error cargando cuentas: ${err.message}`, "err");
    }
});

// ─── STEP 4: Libros ───────────────────────────────────────────────────────────
function renderLibros(cuentas) {
    const container = $("libros-container");
    container.innerHTML = "";

    cuentas.forEach(({ cuenta, banco, moneda }) => {
        const item = document.createElement("div");
        item.className = "libro-item";
        item.id = `lib-${cuenta}`;

        item.innerHTML = `
      <div>
        <div class="libro-name">${escape(cuenta)}</div>
        <div class="libro-banco">${escape(banco)} · ${escape(moneda)}</div>
      </div>
      <div style="display:flex;align-items:center;gap:.6rem">
        <span class="libro-status" id="ls-${cuenta}">Sin subir</span>
        <button class="libro-btn" onclick="selectLibro('${cuenta}')">Subir</button>
        <input type="file" id="lf-${cuenta}" accept=".xlsx,.xlsm" hidden
               onchange="onLibroFile('${cuenta}', this)"/>
      </div>
    `;
        container.appendChild(item);
    });
}

window.selectLibro = function (cuenta) {
    document.getElementById(`lf-${cuenta}`).click();
};

window.onLibroFile = function (cuenta, inp) {
    const file = inp.files[0];
    if (!file) return;
    state.libros[cuenta] = file;

    const item = document.getElementById(`lib-${cuenta}`);
    item.classList.add("loaded");
    document.getElementById(`ls-${cuenta}`).textContent = "✔ " + file.name;
    checkReady();
};

// ─── READY CHECK  ────────────────────────────────────────────────────────────
function checkReady() {
    const allLibros = state.cuentas.every(c => state.libros[c.cuenta]);
    const ready = state.configFile && state.maestroFile && state.empresa &&
        state.cuentas.length > 0 && allLibros;
    $("btn-conciliar").disabled = !ready;
}

// ─── STEP 5: Ejecutar ────────────────────────────────────────────────────────
$("btn-conciliar").addEventListener("click", async () => {
    // Limpiar log
    $("log-area").innerHTML = "";
    $("resultados-card").hidden = true;
    state.jobId = null;

    setStatus("Procesando…", "busy");
    $("btn-conciliar").disabled = true;

    const fd = new FormData();
    fd.append("empresa", state.empresa);
    fd.append("fecha_inicio", $("fecha-inicio").value);
    fd.append("fecha_fin", $("fecha-fin").value);
    fd.append("config", state.configFile);
    fd.append("maestro", state.maestroFile);

    Object.entries(state.libros).forEach(([cuenta, file]) => {
        fd.append(`libro_${cuenta}`, file);
    });

    // Iniciar job
    try {
        const res = await fetch("/api/conciliar", { method: "POST", body: fd });
        const data = await res.json();
        if (data.error) throw new Error(data.error);
        state.jobId = data.job_id;
        listenLog(data.job_id);
    } catch (err) {
        addLog(now(), `Error al iniciar: ${err.message}`, "err");
        setStatus("Error", "error");
        $("btn-conciliar").disabled = false;
    }
});

// ─── SSE Log ─────────────────────────────────────────────────────────────────
function listenLog(jobId) {
    const es = new EventSource(`/api/log/${jobId}`);

    es.onmessage = (e) => {
        const data = JSON.parse(e.data);

        if (data.done) {
            es.close();
            $("btn-conciliar").disabled = false;
            if (data.success) {
                setStatus("Completado ✔", "ok");
                showResultados(data.resultados);
            } else {
                setStatus("Error", "error");
                addLog(now(), `Error crítico: ${data.error}`, "err");
            }
            return;
        }

        addLog(data.ts, data.msg, data.tag);
    };

    es.onerror = () => {
        es.close();
        addLog(now(), "Conexión perdida con el servidor.", "err");
        setStatus("Error", "error");
        $("btn-conciliar").disabled = false;
    };
}

// ─── Resultados ───────────────────────────────────────────────────────────────
function showResultados(r) {
    $("r-normal").textContent = r.total_normal ?? 0;
    $("r-masivo").textContent = r.total_masivo ?? 0;
    $("r-si").textContent = r.total_si ?? 0;
    $("r-no").textContent = r.total_no ?? 0;
    $("resultados-card").hidden = false;
}

$("btn-descargar").addEventListener("click", () => {
    if (state.jobId) {
        window.location.href = `/api/descargar/${state.jobId}`;
    }
});

// ─── Limpiar Log ─────────────────────────────────────────────────────────────
$("btn-clear-log").addEventListener("click", () => {
    $("log-area").innerHTML = '<div class="log-line log-muted">Log limpiado…</div>';
});
