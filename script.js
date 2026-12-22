// ====== ESTADO GLOBAL ======
const STATE = {
    profile: "generico",
    type: null,
    tableName: null,
    headers: [],
    nextRow: 0,
    startCol: 0,
    tablaRef: null
};

// ====== CONFIGURACIÓN DE HERRAMIENTAS ======
const HERRAMIENTAS = [
    { id: "dupes", label: "🔍 Validar duplicados", profiles: ["factura", "inventario"], action: "mostrarSelectorDupes" },
    { id: "cond", label: "🎨 Formato condicional (Barras de datos)", profiles: ["factura", "inventario"], action: "formatoCondicional" },
    { id: "csv", label: "📤 Exportar a CSV", profiles: ["factura", "inventario"], action: "exportarCSV" },
    { id: "stock_bajo", label: "⚠️ Resaltar stock bajo (<10)", profiles: ["inventario"], action: "resaltarStockBajo" },
    { id: "limpiar", label: "🧹 Limpiar formato selección", profiles: ["generico", "factura", "inventario"], action: "limpiarFormato" },
    { id: "hojas", label: "📑 Listar hojas", profiles: ["generico"], action: "listarHojas" }
];

// ====== INICIALIZACIÓN ======
Office.onReady((info) => {
    if (info.host === Office.HostType.Excel) {
        analizarLibro();
    }
});

// ====== ANÁLISIS ROBUSTO ======
async function analizarLibro() {
    try {
        await Excel.run(async (context) => {
            const hoja = context.workbook.worksheets.getActiveWorksheet();
            hoja.load("name");
            await context.sync();

            let headers = [];
            let type = "rango";
            let tableName = null;
            let tablaRef = null;

            // 1. Intentar detectar tabla
            try {
                const tablas = hoja.tables;
                tablas.load("items");
                await context.sync();

                if (tablas.items.length > 0) {
                    type = "tabla";
                    tablaRef = tablas.items[0];
                    tableName = tablaRef.name;

                    const cols = tablaRef.getColumns();
                    cols.load("items/name");
                    await context.sync();
                    headers = cols.items.map(c => c.name);
                }
            } catch (e) {
                console.warn("Error al cargar tabla:", e.message);
            }

            // 2. Si no hay tabla, detectar rango
            if (type === "rango") {
                try {
                    const usado = hoja.getUsedRange();
                    usado.load("rowCount, columnCount, columnIndex, values");
                    await context.sync();

                    if (usado.rowCount >= 1 && usado.columnCount >= 2) {
                        headers = usado.values[0].map(h => String(h).trim()).filter(h => h !== "");
                        STATE.startCol = usado.columnIndex;
                    }
                } catch (e) {
                    console.warn("Error al cargar rango:", e.message);
                }
            }

            // 3. Determinar perfil
            const headersLower = headers.map(h => h.toLowerCase());
            const tiene = (...keys) => keys.some(k => headersLower.includes(k));

            let profile = "generico";
            if (tiene("importe", "iva", "cliente", "total", "base", "factura")) profile = "factura";
            else if (tiene("stock", "referencia", "sku", "cantidad", "ubicacion")) profile = "inventario";

            // 4. Calcular siguiente fila
            let nextRow = 0;
            if (type === "rango") {
                try {
                    const usado2 = hoja.getUsedRange();
                    usado2.load("rowCount");
                    await context.sync();
                    nextRow = usado2.rowCount;
                } catch (e) {
                    nextRow = 1;
                }
            }

            // 5. Actualizar estado
            STATE.profile = profile;
            STATE.type = type;
            STATE.tableName = tableName;
            STATE.headers = headers;
            STATE.nextRow = nextRow;
            STATE.tablaRef = tablaRef;

            // 6. Renderizar UI
            renderDiagnostico(hoja.name, headers, profile, type, tableName);
            renderFormulario(headers);
            renderBotones(profile);
            actualizarSelectorPosicion(headers);
        });
    } catch (error) {
        console.error("Error crítico en analizarLibro:", error);
        feedback("Error al analizar el libro: " + error.message, false);
    }
}

// ====== RENDERIZADO ======
function renderDiagnostico(hoja, headers, profile, type, tableName) {
    const ul = document.getElementById("lista-diagnostico");
    ul.innerHTML = `
        <li>📕 Hoja: <b>${hoja}</b></li>
        <li>🔎 Perfil: <b class="modo">${profile.toUpperCase()}</b></li>
        <li>📦 Tipo: ${type === 'tabla' ? 'Tabla (' + tableName + ')' : 'Rango'}</li>
        <li>🧾 Columnas: ${headers.length > 0 ? headers.join(", ") : 'Ninguna detectada'}</li>
    `;
}

function renderFormulario(headers) {
    const cont = document.getElementById("campos-form");
    const bloque = document.getElementById("bloque-form");
    cont.innerHTML = "";

    if (headers.length < 2) {
        bloque.style.display = "none";
        return;
    }

    bloque.style.display = "block";
    document.getElementById("form-origen").innerText = `Campos detectados: ${headers.length}`;

    headers.forEach((h, i) => {
        const lbl = document.createElement("label");
        lbl.innerText = h;
        const inp = document.createElement("input");
        inp.type = "text";
        inp.id = `inp-${i}`;
        inp.placeholder = `Valor para ${h}`;
        cont.appendChild(lbl);
        cont.appendChild(inp);
    });
}

function renderBotones(profile) {
    const cont = document.getElementById("contenedor-botones");
    cont.innerHTML = "";
    const titulo = document.getElementById("titulo-herramientas");

    titulo.innerText = profile === "factura" ? "💰 Herramientas Facturación" :
                       profile === "inventario" ? "📦 Herramientas Inventario" : "⚙️ Herramientas Generales";

    const visibles = HERRAMIENTAS.filter(h => h.profiles.includes(profile));

    visibles.forEach(herr => {
        const btn = document.createElement("button");
        btn.className = "btn-secondary";
        btn.innerText = herr.label;
        btn.onclick = () => acciones[herr.action]();
        cont.appendChild(btn);
    });
}

function actualizarSelectorPosicion(headers) {
    const select = document.getElementById("col-posicion");
    if (!select) return;
    select.innerHTML = '<option value="final">Al final</option>';
    
    headers.forEach((h, i) => {
        const opt = document.createElement("option");
        opt.value = i;
        opt.innerText = `Después de "${h}"`;
        select.appendChild(opt);
    });
}

// ====== ACCIONES ======
const acciones = {
    // 1. AÑADIR REGISTRO
    anadirRegistro: async () => {
        const valores = STATE.headers.map((_, i) => {
            const el = document.getElementById(`inp-${i}`);
            return el ? el.value : "";
        });

        if (valores.every(v => v === "")) {
            feedback("Rellena al menos un campo.", false);
            return;
        }

        try {
            await Excel.run(async (context) => {
                const hoja = context.workbook.worksheets.getActiveWorksheet();

                if (STATE.type === "tabla") {
                    const tabla = hoja.tables.getItem
