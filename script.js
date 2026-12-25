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

// ====== HELPERS DE FÓRMULAS ======
function indiceALetraCol(idx) {
    let s = "";
    while (idx >= 0) {
        s = String.fromCharCode(65 + (idx % 26)) + s;
        idx = Math.floor(idx / 26) - 1;
    }
    return s;
}
// Convierte [@NombreColumna] -> referencia de celda (C2, C3...) para la fila dada
function transformarFormulaFila(f, nombres, idxAbsolutos, fila) {
    return f.replace(/\[@([^\]]+)\]/g, (m, nombre) => {
        const i = nombres.findIndex(n => n.toLowerCase() === nombre.toLowerCase());
        if (i === -1) return m;
        return indiceALetraCol(idxAbsolutos[i]) + fila;
    });
}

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

// ====== ANÁLISIS (detecta tabla/rango correctamente) ======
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

            // 1) Tabla
            try {
                const tablas = hoja.tables;
                tablas.load("items");
                await context.sync();
                if (tablas.items.length > 0) {
                    type = "tabla";
                    tablaRef = tablas.items[0];
                    tableName = tablaRef.name;

                    try {
                        const cols = tablaRef.columns;
                        cols.load("items/name");
                        await context.sync();
                        headers = cols.items.map(c => c.name);
                    } catch (e) {
                        const hr = tablaRef.getHeaderRowRange();
                        hr.load("values");
                        await context.sync();
                        headers = hr.values[0].map(h => String(h).trim()).filter(Boolean);
                    }

                    const body = tablaRef.getRangeBetweenHeaderAndTotal();
                    body.load("rowCount");
                    await context.sync();
                    STATE.nextRow = body.rowCount + 1;
                }
            } catch (e) {
                console.warn("Tabla no detectada:", e.message);
            }

            // 2) Rango (solo si NO hay tabla)
            if (type === "rango") {
                try {
                    const usado = hoja.getUsedRange();
                    usado.load("rowCount, columnCount, columnIndex, values");
                    await context.sync();
                    if (usado.rowCount >= 1 && usado.columnCount >= 2) {
                        headers = usado.values[0].map(h => String(h).trim()).filter(Boolean);
                        STATE.startCol = usado.columnIndex;
                        STATE.nextRow = usado.rowCount;
                    }
                } catch (e) {
                    console.warn("Rango no detectado:", e.message);
                }
            }

            // 3) Perfil
            const hl = headers.map(h => h.toLowerCase());
            const tiene = (...k) => k.some(x => hl.includes(x));
            let profile = "generico";
            if (tiene("importe", "iva", "cliente", "total", "base", "factura")) profile = "factura";
            else if (tiene("stock", "referencia", "sku", "cantidad", "ubicacion")) profile = "inventario";

            STATE.profile = profile;
            STATE.type = type;
            STATE.tableName = tableName;
            STATE.headers = headers;
            STATE.tablaRef = tablaRef;

            renderDiagnostico(hoja.name, headers, profile, type, tableName);
            renderFormulario(headers);
            renderBotones(profile);
            actualizarSelectorPosicion(headers);
        });
    } catch (error) {
        feedback("Error al analizar: " + error.message, false);
    }
}

// ====== RENDERIZADO ======
function renderDiagnostico(hoja, headers, profile, type, tableName) {
    document.getElementById("lista-diagnostico").innerHTML = `
        <li>📕 Hoja: <b>${hoja}</b></li>
        <li>🔎 Perfil: <b class="modo">${profile.toUpperCase()}</b></li>
        <li>📦 Tipo: ${type === 'tabla' ? 'Tabla (' + tableName + ')' : 'Rango'}</li>
        <li>🧾 Columnas: ${headers.length ? headers.join(", ") : 'Ninguna'}</li>`;
}
function renderFormulario(headers) {
    const cont = document.getElementById("campos-form");
    const bloque = document.getElementById("bloque-form");
    cont.innerHTML = "";
    if (headers.length < 2) { bloque.style.display = "none"; return; }
    bloque.style.display = "block";
    document.getElementById("form-origen").innerText = `Campos detectados: ${headers.length}`;
    headers.forEach((h, i) => {
        const lbl = document.createElement("label"); lbl.innerText = h;
        const inp = document.createElement("input");
        inp.type = "text"; inp.id = `inp-${i}`; inp.name = `inp-${i}`; inp.placeholder = `Valor para ${h}`;
        cont.appendChild(lbl); cont.appendChild(inp);
    });
}
function renderBotones(profile) {
    const cont = document.getElementById("contenedor-botones"); cont.innerHTML = "";
    document.getElementById("titulo-herramientas").innerText =
        profile === "factura" ? "💰 Herramientas Facturación" :
        profile === "inventario" ? "📦 Herramientas Inventario" : "⚙️ Herramientas Generales";
    HERRAMIENTAS.filter(h => h.profiles.includes(profile)).forEach(herr => {
        const btn = document.createElement("button");
        btn.className = "btn-secondary"; btn.innerText = herr.label;
        btn.onclick = () => acciones[herr.action]();
        cont.appendChild(btn);
    });
}
function actualizarSelectorPosicion(headers) {
    const sel = document.getElementById("col-posicion"); if (!sel) return;
    sel.innerHTML = '<option value="final">Al final</option>';
    headers.forEach((h, i) => {
        const opt = document.createElement("option"); opt.value = i; opt.innerText = `Después de "${h}"`;
        sel.appendChild(opt);
    });
}

// ====== ACCIONES ======
const acciones = {
    anadirRegistro: async () => {
        const valores = STATE.headers.map((_, i) => { const el = document.getElementById(`inp-${i}`); return el ? el.value : ""; });
        if (valores.every(v => v === "")) { feedback("Rellena al menos un campo.", false); return; }
        try {
            await Excel.run(async (context) => {
                const hoja = context.workbook.worksheets.getActiveWorksheet();
                if (STATE.type === "tabla") {
                    hoja.tables.getItem(STATE.tableName).addRow(null, [valores]);
                } else {
                    hoja.getRangeByIndexes(STATE.nextRow, STATE.startCol, 1, valores.length).values = [valores];
                    STATE.nextRow++;
                }
                await context.sync();
                STATE.headers.forEach((_, i) => { const el = document.getElementById(`inp-${i}`); if (el) el.value = ""; });
                feedback("✅ Registro añadido.", true);
            });
        } catch (e) { feedback("❌ " + e.message, false); }
    },

    // ===== AÑADIR COLUMNA PERSONALIZADA (enfoque robusto) =====
    anadirColumna: async () => {
        const nombre = document.getElementById("col-nombre").value.trim();
        const formula = document.getElementById("col-formula").value.trim();
        const posicion = document.getElementById("col-posicion").value;
        if (!nombre) { feedback("Introduce un nombre para la columna.", false); return; }
        if (!formula) { feedback("Introduce una fórmula.", false); return; }
        if (!formula.startsWith("=")) { feedback("La fórmula debe comenzar con '='", false); return; }

        try {
            // PASO A: comprobar existencia en un run SEPARADO (evita proxies raros)
            await Excel.run(async (context) => {
                const hoja = context.workbook.worksheets.getActiveWorksheet();
                if (STATE.type === "tabla") {
                    const col = hoja.tables.getItem(STATE.tableName).columns.getItemOrNullObject(nombre);
                    col.load("isNullObject");
                    await context.sync();
                    if (!col.isNullObject) throw new Error("EXISTS");
                }
            }).catch(e => {
                if (e.message === "EXISTS") { feedback(`La columna '${nombre}' ya existe.`, false); throw e; }
            });

            // PASO B: crear columna + fórmula
            await Excel.run(async (context) => {
                const hoja = context.workbook.worksheets.getActiveWorksheet();

                if (STATE.type === "tabla") {
                    const tabla = hoja.tables.getItem(STATE.tableName);
                    const header = tabla.getHeaderRowRange();
                    header.load("values, columnIndex");
                    await context.sync();
                    const nombres = header.values[0].map(h => String(h).trim());
                    const idxAbs = nombres.map((_, i) => header.columnIndex + i);

                    tabla.columns.add(undefined, nombre);
                    await context.sync();
                    console.log("✅ Columna creada:", nombre);

                    const col = tabla.columns.getItem(nombre);
                    const body = col.getRangeBetweenHeaderAndTotal();
                    body.load("rowCount, rowIndex");
                    await context.sync();

                    if (body.rowCount > 0) {
                        const fila0 = body.rowIndex + 1;
                        const arr = [];
                        for (let i = 0; i < body.rowCount; i++) arr.push([transformarFormulaFila(formula, nombres, idxAbs, fila0 + i)]);
                        try {
                            body.formulas = arr;
                            await context.sync();
                            feedback(`✅ Columna '${nombre}' con fórmula en ${body.rowCount} fila(s).`, true);
                        } catch (eF) {
                            // Fallback: fila a fila
                            console.warn("Array 2D falló, probando celda a celda:", eF.message);
                            for (let i = 0; i < body.rowCount; i++) {
                                body.getCell(i, 0).formulas = [[transformarFormulaFila(formula, nombres, idxAbs, fila0 + i)]];
                                await context.sync();
                            }
                            feedback(`✅ Columna '${nombre}' con fórmula (celda a celda).`, true);
                        }
                    } else {
                        feedback(`⚠️ Columna '${nombre}' creada. Tabla sin filas de datos.`, true);
                    }
                } else {
                    // RANGO (ya funciona, intacto)
                    const usado = hoja.getUsedRange();
                    usado.load("columnCount, rowCount, rowIndex, columnIndex");
                    await context.sync();
                    const filaDatos = usado.rowIndex + 1;
                    let colIdx;
                    if (posicion === "final") colIdx = usado.columnIndex + usado.columnCount;
                    else {
                        colIdx = usado.columnIndex + parseInt(posicion) + 1;
                        hoja.getRangeByIndexes(0, colIdx, 1, 1).getEntireColumn().insert(Excel.InsertShiftDirection.right);
                        await context.sync();
                    }
                    hoja.getCell(usado.rowIndex, colIdx).values = [[nombre]];
                    hoja.getCell(usado.rowIndex, colIdx).format.font.bold = true;
                    await context.sync();
                    hoja.getCell(filaDatos, colIdx).formulas = [[formula]];
                    await context.sync();
                    feedback(`✅ Columna '${nombre}' insertada. Fórmula en fila ${filaDatos + 1}.`, true);
                }

                document.getElementById("col-nombre").value = "";
                document.getElementById("col-formula").value = "";
                await analizarLibro();
            });
        } catch (e) {
            if (e.message !== "EXISTS") feedback("❌ " + (e.message || JSON.stringify(e)), false);
        }
    },

    mostrarSelectorDupes: () => {
        const sel = document.getElementById("select-columna"); sel.innerHTML = "";
        STATE.headers.forEach(h => { const o = document.createElement("option"); o.value = h; o.innerText = h; sel.appendChild(o); });
        document.getElementById("bloque-dupes").style.display = "block";
        feedback("Selecciona la columna y pulsa 'Validar ahora'.", true);
    },

    ejecutarDuplicados: async () => {
        const colNombre = document.getElementById("select-columna").value;
        try {
            await Excel.run(async (context) => {
                const hoja = context.workbook.worksheets.getActiveWorksheet();
                let rango;
                if (STATE.type === "tabla") {
                    rango = hoja.tables.getItem(STATE.tableName).columns.getItem(colNombre).getRangeBetweenHeaderAndTotal();
                } else {
                    const u = hoja.getUsedRange(); u.load("rowCount, columnIndex, values"); await context.sync();
                    const idx = u.values[0].map(h => String(h).trim()).indexOf(colNombre);
                    if (idx === -1) { feedback("Columna no encontrada.", false); return; }
                    rango = hoja.getRangeByIndexes(u.rowIndex + 1, u.columnIndex + idx, u.rowCount - 1, 1);
                }
                rango.load("values"); await context.sync();
                const vals = rango.values.flat(); const vistos = new Set(), dup = new Set();
                vals.forEach(v => { const s = String(v).trim(); if (s && s !== "null") { if (vistos.has(s)) dup.add(s); else vistos.add(s); } });
                if (!dup.size) { feedback(`No hay duplicados en '${colNombre}'.`, true); return; }
                for (let i = 0; i < vals.length; i++) if (dup.has(String(vals[i]).trim())) rango.getCell(i, 0).format.fill.color = "#FFC7CE";
                await context.sync();
                feedback(`${dup.size} duplicados en '${colNombre}'.`, true);
            });
        } catch (e) { feedback("❌ " + e.message, false); }
    },

    quitarResaltado: async () => {
        const colNombre = document.getElementById("select-columna").value;
        try {
            await Excel.run(async (context) => {
                const hoja = context.workbook.worksheets.getActiveWorksheet();
                let rango;
                if (STATE.type === "tabla") rango = hoja.tables.getItem(STATE.tableName).columns.getItem(colNombre).getRangeBetweenHeaderAndTotal();
                else {
                    const u = hoja.getUsedRange(); u.load("rowCount, columnIndex, values"); await context.sync();
                    const idx = u.values[0].map(h => String(h).trim()).indexOf(colNombre);
                    rango = hoja.getRangeByIndexes(u.rowIndex + 1, u.columnIndex + idx, u.rowCount - 1, 1);
                }
                rango.format.fill.clear(); await context.sync();
                feedback("Resaltado quitado.", true);
            });
        } catch (e) { feedback("❌ " + e.message, false); }
    },

    formatoCondicional: async () => {
        try {
            await Excel.run(async (context) => {
                const hoja = context.workbook.worksheets.getActiveWorksheet();
                let n = 0;
                const aplicar = async (r) => { try { const cf = r.format.conditionalFormats.add(Excel.ConditionalFormatType.dataBar); cf.dataBar.barColor = "#0078d4"; return true; } catch (e) { return false; } };
                const esNum = (v) => typeof v === 'number' || (!isNaN(parseFloat(v)) && isFinite(v));
                if (STATE.type === "tabla") {
                    const t = hoja.tables.getItem(STATE.tableName);
                    for (let i = 0; i < t.columns.count; i++) {
                        const col = t.columns.getItemAt(i).getRangeBetweenHeaderAndTotal(); col.load("values"); await context.sync();
                        const vals = col.values.flat().filter(v => v !== "" && v !== null);
                        if (vals.filter(esNum).length > vals.length * 0.5 && await aplicar(col)) n++;
                    }
                } else {
                    for (let i = 0; i < STATE.headers.length; i++) {
                        const col = hoja.getRangeByIndexes(STATE.nextRow - 1 >= 1 ? 1 : 1, STATE.startCol + i, Math.max(1, STATE.nextRow - 1), 1);
                        col.load("values"); await context.sync();
                        const vals = col.values.flat().filter(v => v !== "" && v !== null);
                        if (vals.filter(esNum).length > vals.length * 0.5 && await aplicar(col)) n++;
                    }
                }
                feedback(n ? `✅ Barras en ${n} columna(s).` : "No hay columnas numéricas.", !!n);
            });
        } catch (e) { feedback("❌ " + e.message, false); }
    },

    exportarCSV: async () => {
        try {
            await Excel.run(async (context) => {
                const hoja = context.workbook.worksheets.getActiveWorksheet();
                let datos;
                if (STATE.type === "tabla") { const r = hoja.tables.getItem(STATE.tableName).getRange(); r.load("values"); await context.sync(); datos = r.values; }
                else { const u = hoja.getUsedRange(); u.load("values"); await context.sync(); datos = u.values; }
                const csv = datos.map(row => row.map(c => `"${String(c).replace(/"/g, '""')}"`).join(";")).join("\n");
                const url = URL.createObjectURL(new Blob(["\ufeff" + csv], { type: "text/csv;charset=utf-8;" }));
                const a = document.createElement("a"); a.href = url; a.download = `export_${STATE.tableName || "datos"}_${Date.now()}.csv`; a.click();
                feedback("✅ CSV descargado.", true);
            });
        } catch (e) { feedback("❌ " + e.message, false); }
    },

    resaltarStockBajo: async () => {
        try {
            await Excel.run(async (context) => {
                const hoja = context.workbook.worksheets.getActiveWorksheet();
                const idx = STATE.headers.findIndex(h => h.toLowerCase().includes("stock"));
                if (idx === -1) { feedback("No hay columna 'Stock'.", false); return; }
                let rango;
                if (STATE.type === "tabla") rango = hoja.tables.getItem(STATE.tableName).columns.getItemAt(idx).getRangeBetweenHeaderAndTotal();
                else rango = hoja.getRangeByIndexes(1, STATE.startCol + idx, Math.max(1, STATE.nextRow - 1), 1);
                rango.format.conditionalFormats.addExcelCellIsRule(Excel.ConditionalFormatOperator.lessThan, ["10"], null, { color: "#FF0000" });
                await context.sync(); feedback("✅ Stock bajo resaltado.", true);
            });
        } catch (e) { feedback("❌ " + e.message, false); }
    },

    limpiarFormato: async () => {
        try { await Excel.run(async (c) => { c.workbook.getSelectedRange().format.clear(); await c.sync(); feedback("✅ Formato limpiado.", true); }); }
        catch (e) { feedback("❌ " + e.message, false); }
    },

    listarHojas: async () => {
        try { await Excel.run(async (c) => { const hs = c.workbook.worksheets; hs.load("items/name"); await c.sync(); feedback("📑 " + hs.items.map(h => h.name).join(", "), true); }); }
        catch (e) { feedback("❌ " + e.message, false); }
    }
};

function feedback(msg, ok) {
    const s = document.getElementById("estado"); s.innerText = msg; s.style.color = ok ? "#107c10" : "#a80000";
    setTimeout(() => { s.innerText = ""; }, 6000);
}
