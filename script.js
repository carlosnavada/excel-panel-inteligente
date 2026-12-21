// ====== ESTADO GLOBAL ======
const STATE = {
    profile: "generico", // factura, inventario, generico
    type: null,          // 'tabla' o 'rango'
    tableName: null,
    headers: [],
    nextRow: 0
};

// ====== CONFIGURACIÓN DE HERRAMIENTAS ======
// Define qué botones aparecen en cada perfil
const HERRAMIENTAS = [
    // Facturación
    { id: "iva", label: "🧮 Añadir columna IVA (21%)", profiles: ["factura"], action: "anadirIVA" },
    { id: "dupes", label: "🔍 Validar duplicados (1ª col)", profiles: ["factura", "inventario"], action: "validarDuplicados" },
    { id: "cond", label: "🎨 Formato condicional (Numéricos)", profiles: ["factura", "inventario"], action: "formatoCondicional" },
    { id: "csv", label: "📤 Exportar a CSV", profiles: ["factura", "inventario"], action: "exportarCSV" },
    // Inventario
    { id: "stock_bajo", label: "⚠️ Resaltar stock bajo (<10)", profiles: ["inventario"], action: "resaltarStockBajo" },
    // General
    { id: "limpiar", label: "🧹 Limpiar formato selección", profiles: ["generico", "factura", "inventario"], action: "limpiarFormato" },
    { id: "hojas", label: "📑 Listar hojas", profiles: ["generico"], action: "listarHojas" }
];

// ====== INICIALIZACIÓN ======
Office.onReady((info) => {
    if (info.host === Office.HostType.Excel) {
        analizarLibro();
    }
});

// ====== NÚCLEO: ANÁLISIS Y DETECCIÓN ======
async function analizarLibro() {
    try {
        await Excel.run(async (context) => {
            const hoja = context.workbook.worksheets.getActiveWorksheet();
            hoja.load("name");
            const tablas = hoja.tables;
            tablas.load("items");
            await context.sync();

            let headers = [];
            let type = "rango";
            let tableName = null;

            // 1. Prioridad: Tablas
            if (tablas.items.length > 0) {
                type = "tabla";
                tableName = tablas.items[0].name;
                const cols = tablas.items[0].getColumns();
                cols.load("items/name");
                await context.sync();
                headers = cols.items.map(c => c.name);
            } 
            // 2. Secundario: Rango con cabecera en fila 1
            else {
                const usado = hoja.getUsedRange();
                usado.load("rowCount, columnCount, values");
                await context.sync();
                if (usado.rowCount >= 1 && usado.columnCount >= 2) {
                    headers = usado.values[0].map(h => String(h).trim()).filter(h => h !== "");
                }
            }

            // 3. Determinar Perfil
            const headersLower = headers.map(h => h.toLowerCase());
            const tiene = (...keys) => keys.some(k => headersLower.includes(k));
            
            let profile = "generico";
            if (tiene("importe", "iva", "cliente", "total", "base")) profile = "factura";
            else if (tiene("stock", "referencia", "sku", "cantidad", "ubicacion")) profile = "inventario";

            // Actualizar Estado
            STATE.profile = profile;
            STATE.type = type;
            STATE.tableName = tableName;
            STATE.headers = headers;
            
            // Calcular siguiente fila libre (para rangos)
            if (type === "rango") {
                const usado2 = hoja.getUsedRange();
                usado2.load("rowCount");
                await context.sync();
                STATE.nextRow = usado2.rowCount; // Índice 0-based, así que es la fila siguiente
            }

            // 4. Renderizar UI
            renderDiagnostico(hoja.name, headers, profile, type, tableName);
            renderFormulario(headers);
            renderBotones(profile);
        });
    } catch (error) {
        console.error(error);
        feedback("Error al analizar: " + error.message, false);
    }
}

// ====== RENDERIZADO UI ======
function renderDiagnostico(hoja, headers, profile, type, tableName) {
    const ul = document.getElementById("lista-diagnostico");
    ul.innerHTML = `
        <li>📕 Hoja: <b>${hoja}</b></li>
        <li>🔎 Perfil: <b class="modo">${profile.toUpperCase()}</b></li>
        <li>📦 Tipo: ${type === 'tabla' ? 'Tabla ('+tableName+')' : 'Rango'}</li>
        <li>🧾 Columnas: ${headers.join(", ")}</li>
    `;
}

function renderFormulario(headers) {
    const cont = document.getElementById("campos-form");
    const bloque = document.getElementById("bloque-form");
    cont.innerHTML = "";
    
    // Solo mostrar formulario si hay al menos 2 columnas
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

// ====== ACCIONES (LÓGICA DE NEGOCIO) ======
const acciones = {
    // 1. AÑADIR REGISTRO (Formulario)
    anadirRegistro: async () => {
        const valores = STATE.headers.map((_, i) => {
            const el = document.getElementById(`inp-${i}`);
            return el ? el.value : "";
        });

        if (valores.every(v => v === "")) { feedback("Rellena al menos un campo.", false); return; }

        try {
            await Excel.run(async (context) => {
                const hoja = context.workbook.worksheets.getActiveWorksheet();
                
                if (STATE.type === "tabla") {
                    const tabla = hoja.tables.getItem(STATE.tableName);
                    tabla.addRow(null, [valores]); // null = al final
                    feedback(`Registro añadido a tabla '${STATE.tableName}'.`, true);
                } else {
                    // Rango: escribir en la siguiente fila libre
                    const rango = hoja.getRangeByIndexes(STATE.nextRow, 0, 1, valores.length);
                    rango.values = [valores];
                    STATE.nextRow++; // Avanzar contador
                    feedback("Registro añadido al rango.", true);
                }
                
                // Limpiar inputs
                STATE.headers.forEach((_, i) => {
                    const el = document.getElementById(`inp-${i}`);
                    if (el) el.value = "";
                });
            });
        } catch (e) { feedback("Error: " + e.message, false); }
    },

    // 2. AÑADIR COLUMNA IVA (Corregido)
    anadirIVA: async () => {
        try {
            await Excel.run(async (context) => {
                const hoja = context.workbook.worksheets.getActiveWorksheet();
                
                if (STATE.type === "tabla") {
                    const tabla = hoja.tables.getItem(STATE.tableName);
                    // Verificar si ya existe
                    try {
                        const colExistente = tabla.columns.getItem("IVA");
                        await context.sync();
                        feedback("La columna IVA ya existe en la tabla.", false);
                        return;
                    } catch (e) { /* No existe, continuamos */ }

                    const nuevaCol = tabla.columns.add("IVA", null);
                    
                    // Buscar columna "Importe" o "Base" para la fórmula
                    const headers = await tabla.getHeaderRowRange().values;
                    const idxImp = headers[0].findIndex(h => String(h).toLowerCase().includes("importe") || String(h).toLowerCase().includes("base"));
                    
                    if (idxImp > -1 && tabla.rows.count > 0) {
                        const nombreCol = headers[0][idxImp];
                        // Fórmula estructurada: =[@Importe]*0,21
                        // Nota: Excel JS API acepta punto para decimales en fórmulas programáticamente
                        const formula = `=[@${nombreCol}]*0.21`;
                        nuevaCol.getDataBodyRange().formulas = Array(tabla.rows.count).fill([formula]);
                    }
                    feedback("Columna IVA añadida a la tabla con fórmula.", true);
                } else {
                    // Rango
                    const usado = hoja.getUsedRange();
                    usado.load("columnCount, rowCount");
                    await context.sync();
                    
                    const colIdx = usado.columnCount; // Primera columna libre
                    hoja.getCell(0, colIdx).values = [["IVA"]];
                    hoja.getCell(0, colIdx).format.font.bold = true;

                    // Buscar columna Importe
                    const headers = usado.load("values"); // Recargar values
                    // (Simplificación: asumimos Importe es la columna anterior o buscamos)
                    // Para robustez, aplicamos fórmula a la columna anterior (RC[-1])
                    if (usado.rowCount > 1) {
                        const rangoF = hoja.getRangeByIndexes(1, colIdx, usado.rowCount - 1, 1);
                        rangoF.formulaR1C1 = "=RC[-1]*0.21"; // 21% sobre la columna anterior
                    }
                    feedback("Columna IVA añadida al rango.", true);
                }
            });
        } catch (e) { feedback("Error IVA: " + e.message, false); }
    },

    // 3. VALIDAR DUPLICADOS (1ª Columna)
    validarDuplicados: async () => {
        try {
            await Excel.run(async (context) => {
                const hoja = context.workbook.worksheets.getActiveWorksheet();
                let rangoDatos;
                
                if (STATE.type === "tabla") {
                    const tabla = hoja.tables.getItem(STATE.tableName);
                    if (tabla.rows.count === 0) { feedback("Tabla vacía.", false); return; }
                    rangoDatos = tabla.columns.getItemAt(0).getDataBodyRange();
                } else {
                    if (STATE.nextRow <= 1) { feedback("Sin datos.", false); return; }
                    rangoDatos = hoja.getRangeByIndexes(1, 0, STATE.nextRow - 1, 1);
                }
                
                rangoDatos.load("values");
                await context.sync();
                
                const valores = rangoDatos.values.flat();
                const vistos = new Set();
                const duplicados = new Set();
                
                valores.forEach(v => {
                    if (vistos.has(v)) duplicados.add(v);
                    else vistos.add(v);
                });

                if (duplicados.size === 0) { feedback("No hay duplicados.", true); return; }

                // Resaltar en rojo
                // Nota: Para resaltar celdas específicas necesitamos iterar o usar formato condicional
                // Aquí usamos un enfoque simple: recorrer y pintar
                for (let i = 0; i < valores.length; i++) {
                    if (duplicados.has(valores[i])) {
                        rangoDatos.getCell(i, 0).format.fill.color = "#FFC7CE"; // Rojo claro
                        rangoDatos.getCell(i, 0).format.font.color = "#9C0006"; // Rojo oscuro
                    }
                }
                feedback(`${duplicados.size} valores duplicados resaltados.`, true);
            });
        } catch (e) { feedback("Error: " + e.message, false); }
    },

    // 4. EXPORTAR A CSV
    exportarCSV: async () => {
        try {
            await Excel.run(async (context) => {
                const hoja = context.workbook.worksheets.getActiveWorksheet();
                let datos;
                
                if (STATE.type === "tabla") {
                    const tabla = hoja.tables.getItem(STATE.tableName);
                    const rango = tabla.getRange();
                    rango.load("values");
                    await context.sync();
                    datos = rango.values;
                } else {
                    const usado = hoja.getUsedRange();
                    usado.load("values");
                    await context.sync();
                    datos = usado.values;
                }

                // Convertir a CSV (separador punto y coma para ES)
                const csv = datos.map(row => row.map(cell => `"${String(cell).replace(/"/g, '""')}"`).join(";")).join("\n");
                
                // Descargar
                const blob = new Blob(["\ufeff" + csv], { type: "text/csv;charset=utf-8;" }); // \ufeff para BOM UTF-8
                const url = URL.createObjectURL(blob);
                const link = document.createElement("a");
                link.href = url;
                link.download = `export_${STATE.tableName || "datos"}_${Date.now()}.csv`;
                link.click();
                feedback("CSV descargado.", true);
            });
        } catch (e) { feedback("Error: " + e.message, false); }
    },

    // 5. FORMATO CONDICIONAL (Barras de datos en columnas numéricas)
    formatoCondicional: async () => {
        try {
            await Excel.run(async (context) => {
                const hoja = context.workbook.worksheets.getActiveWorksheet();
                let rangoDatos;
                
                if (STATE.type === "tabla") {
                    const tabla = hoja.tables.getItem(STATE.tableName);
                    if (tabla.rows.count === 0) { feedback("Tabla vacía.", false); return; }
                    // Aplicar a todas las columnas excepto la primera (suele ser ID/Texto)
                    for (let i = 1; i < tabla.columns.count; i++) {
                        const col = tabla.columns.getItemAt(i).getDataBodyRange();
                        col.format.dataBar.color = "#0078d4";
                    }
                } else {
                    // Rango: columnas 1 a N
                    for (let i = 1; i < STATE.headers.length; i++) {
                        const col = hoja.getRangeByIndexes(1, i, STATE.nextRow - 1, 1);
                        col.format.dataBar.color = "#0078d4";
                    }
                }
                feedback("Barras de datos aplicadas.", true);
            });
        } catch (e) { feedback("Error: " + e.message, false); }
    },

    // 6. RESALTAR STOCK BAJO (Específico Inventario)
    resaltarStockBajo: async () => {
        try {
            await Excel.run(async (context) => {
                const hoja = context.workbook.worksheets.getActiveWorksheet();
                // Asumimos columna "Stock" o la 2ª columna numérica
                // Simplificación: buscar columna "Stock"
                const idxStock = STATE.headers.findIndex(h => h.toLowerCase().includes("stock"));
                if (idxStock === -1) { feedback("No se encontró columna 'Stock'.", false); return; }

                let rangoCol;
                if (STATE.type === "tabla") {
                    const tabla = hoja.tables.getItem(STATE.tableName);
                    rangoCol = tabla.columns.getItemAt(idxStock).getDataBodyRange();
                } else {
                    rangoCol = hoja.getRangeByIndexes(1, idxStock, STATE.nextRow - 1, 1);
                }

                // Formato condicional: Celda < 10 -> Rojo
                const regla = rangoCol.format.conditionalFormats.addExcelCellIsRule(
                    Excel.ConditionalFormatOperator.lessThan, 
                    ["10"], 
                    null, 
                    { color: "#FF0000" }
                );
                feedback("Stock bajo (<10) resaltado.", true);
            });
        } catch (e) { feedback("Error: " + e.message, false); }
    },

    // 7. LIMPIAR FORMATO
    limpiarFormato: async () => {
        try {
            await Excel.run(async (context) => {
                const rango = context.workbook.getSelectedRange();
                rango.format.clear();
                feedback("Formato limpiado.", true);
            });
        } catch (e) { feedback("Error: " + e.message, false); }
    },

    // 8. LISTAR HOJAS
    listarHojas: async () => {
        try {
            await Excel.run(async (context) => {
                const hojas = context.workbook.worksheets;
                hojas.load("items/name");
                await context.sync();
                const nombres = hojas.items.map(h => h.name).join(", ");
                feedback("Hojas: " + nombres, true);
            });
        } catch (e) { feedback("Error: " + e.message, false); }
    }
};

// ====== UTILIDAD ======
function feedback(msg, ok) {
    const s = document.getElementById("estado");
    s.innerText = (ok ? "✅ " : "❌ ") + msg;
    s.style.color = ok ? "#107c10" : "#a80000";
    setTimeout(() => { s.innerText = ""; }, 5000);
}
