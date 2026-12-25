carlosnavada
excel-panel-inteligente
Repository navigation
Code
Issues
Pull requests
Agents
Actions
Projects
Wiki
Security and quality
Insights
Settings
Files
Go to file
t
T
icon.png
index.html
manifest.xml
script.js
styles.css
excel-panel-inteligente
/script.js
carlosnavada
carlosnavada
Update script.js
5dd6e64
 · 
27 minutes ago

Code

Blame
650 lines (562 loc) · 27 KB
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

// Convierte índice de columna (0-based) a letra A, B, ... AA, AB...
function indiceALetraCol(idx) {
    let s = "";
    while (idx >= 0) {
        s = String.fromCharCode(65 + (idx % 26)) + s;
        idx = Math.floor(idx / 26) - 1;
    }
    return s;
}

function transformarFormulaFila(f, nombres, idxAbsolutos, fila) {
    return f.replace(/\[@([^\]]+)\]/g, (m, nombre) => {
        const i = nombres.findIndex(n => n.toLowerCase() === nombre.toLowerCase());
        if (i === -1) return m;
        return indiceALetraCol(idxAbsolutos[i]) + fila;
    });
}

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

            // 1. Detectar tabla
            try {
                const tablas = hoja.tables;
                tablas.load("items");
                await context.sync();

                if (tablas.items.length > 0) {
                    type = "tabla";
                    tablaRef = tablas.items[0];
                    tableName = tablaRef.name;
                    console.log("✅ Tabla detectada:", tableName);

                    // Intentar cargar columnas
                    try {
                        const cols = tablaRef.columns;
                        cols.load("items/name");
                        await context.sync();
                        headers = cols.items.map(c => c.name);
                        console.log("📋 Columnas:", headers);
                    } catch (e) {
                        console.warn("⚠️ Falló columns, intentando getHeaderRowRange:", e.message);
                        // Fallback: obtener encabezados desde la fila de encabezado
                        try {
                            const headerRange = tablaRef.getHeaderRowRange();
                            headerRange.load("values");
                            await context.sync();
                            headers = headerRange.values[0].map(h => String(h).trim()).filter(h => h !== "");
                            console.log("📋 Columnas (fallback):", headers);
                        } catch (e2) {
                            console.error("❌ No se pudieron obtener encabezados:", e2.message);
                            headers = [];
                        }
                    }

                    // Calcular nextRow
                    try {
                        const bodyRange = tablaRef.getRangeBetweenHeaderAndTotal();
                        bodyRange.load("rowCount");
                        await context.sync();
                        STATE.nextRow = bodyRange.rowCount + 1;
                        console.log("📏 Filas de datos:", bodyRange.rowCount);
                    } catch (e) {
                        STATE.nextRow = 1;
                    }

                    // NO cambiar type a "rango" aunque falle algo
                }
            } catch (e) {
                console.warn("Error al cargar tablas:", e.message);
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
                        STATE.nextRow = usado.rowCount;
                        console.log("📋 Rango detectado - Columnas:", headers);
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

            // 4. Actualizar estado
            STATE.profile = profile;
            STATE.type = type;
            STATE.tableName = tableName;
            STATE.headers = headers;
            STATE.tablaRef = tablaRef;

            console.log("🎯 Estado final:", { type, tableName, profile, headersCount: headers.length });

            // 5. Renderizar UI
            renderDiagnostico(hoja.name, headers, profile, type, tableName);
            renderFormulario(headers);
            renderBotones(profile);
            actualizarSelectorPosicion(headers);
        });
    } catch (error) {
        console.error("Error crítico:", error);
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
                    const tabla = hoja.tables.getItem(STATE.tableName);
                    tabla.addRow(null, [valores]);
                    feedback(`Registro añadido a tabla '${STATE.tableName}'.`, true);
                } else {
                    const rango = hoja.getRangeByIndexes(STATE.nextRow, STATE.startCol, 1, valores.length);
                    rango.values = [valores];
                    STATE.nextRow++;
                    feedback("Registro añadido al rango.", true);
                }

                STATE.headers.forEach((_, i) => {
                    const el = document.getElementById(`inp-${i}`);
                    if (el) el.value = "";
                });
            });
        } catch (e) {
            feedback("Error: " + e.message, false);
        }
    },
    
   // ====== ACCIÓN: AÑADIR COLUMNA (CORREGIDA) ======
    anadirColumna: async () => {
        const nombre = document.getElementById("col-nombre").value.trim();
        const formula = document.getElementById("col-formula").value.trim();
        const posicion = document.getElementById("col-posicion").value;
    
        if (!nombre) { feedback("Introduce un nombre para la columna.", false); return; }
        if (!formula) { feedback("Introduce una fórmula.", false); return; }
        if (!formula.startsWith("=")) { feedback("La fórmula debe comenzar con '='", false); return; }
    
        try {
            await Excel.run(async (context) => {
                const hoja = context.workbook.worksheets.getActiveWorksheet();
    
                if (STATE.type === "tabla") {
                    const tabla = hoja.tables.getItem(STATE.tableName);
    
                    // 1) ¿Ya existe?
                    const existente = tabla.columns.getItemOrNullObject(nombre);
                    existente.load("isNullObject");
                    await context.sync();
                    if (!existente.isNullObject) {
                        feedback(`La columna '${nombre}' ya existe.`, false);
                        return;
                    }
    
                    // 2) Leer layout ANTES de añadir
                    const header = tabla.getHeaderRowRange();
                    header.load("values, columnIndex");
                    await context.sync();
                    const nombres = header.values[0].map(h => String(h).trim());
                    const idxAbsolutos = nombres.map((_, i) => header.columnIndex + i);
    
                    // 3) Crear la columna (firma CORRECTA: undefined = al final, nombre = 2º parámetro)
                    tabla.columns.add(undefined, nombre);
                    await context.sync();
                    console.log("✅ Columna creada:", nombre);
    
                    // 4) Fórmula en sync aparte (si falla, la columna queda creada)
                    const col = tabla.columns.getItem(nombre);
                    const body = col.getRangeBetweenHeaderAndTotal();
                    body.load("rowCount, rowIndex");
                    await context.sync();
    
                    if (body.rowCount > 0) {
                        const filaInicio = body.rowIndex + 1;   // 1-based
                        const arr = [];
                        for (let i = 0; i < body.rowCount; i++) {
                            arr.push([transformarFormulaFila(formula, nombres, idxAbsolutos, filaInicio + i)]);
                        }
                        try {
                            body.formulas = arr;
                            await context.sync();
                            body.load("formulas, values");
                            await context.sync();
                            console.log("🔎 fila1 formula:", body.formulas[0][0], "| value:", body.values[0][0]);
                            feedback(`✅ Columna '${nombre}' creada con fórmula en ${body.rowCount} fila(s) (columna calculada).`, true);
                        } catch (eF) {
                            feedback(`⚠️ Columna '${nombre}' creada, pero la fórmula falló: ${eF.message}`, false);
                        }
                    } else {
                        feedback(`⚠️ Columna '${nombre}' creada. Tabla sin filas de datos.`, true);
                    }
    
                    if (posicion !== "final") {
                        feedback("ℹ️ En tablas la columna se añade al final (las refs estructuradas no dependen de posición).", true);
                    }
    
                } else {
                    // ===== RANGOS (ya te funciona, sin cambios) =====
                    const usado = hoja.getUsedRange();
                    usado.load("columnCount, rowCount, rowIndex, columnIndex");
                    await context.sync();
    
                    const filaDatos = usado.rowIndex + 1;
    
                    let colIdx;
                    if (posicion === "final") {
                        colIdx = usado.columnIndex + usado.columnCount;
                    } else {
                        colIdx = usado.columnIndex + parseInt(posicion) + 1;
                        hoja.getRangeByIndexes(0, colIdx, 1, 1).getEntireColumn()
                            .insert(Excel.InsertShiftDirection.right);
                        await context.sync();
                    }
    
                    hoja.getCell(usado.rowIndex, colIdx).values = [[nombre]];
                    hoja.getCell(usado.rowIndex, colIdx).format.font.bold = true;
                    await context.sync();
    
                    hoja.getCell(filaDatos, colIdx).formulas = [[formula]];
                    await context.sync();
    
                    const celda = hoja.getCell(filaDatos, colIdx);
                    celda.load("formulas, values");
                    await context.sync();
                    console.log("🔎 Rango fila", filaDatos + 1, "→", celda.formulas[0][0], "|", celda.values[0][0]);
    
                    feedback(`✅ Columna '${nombre}' insertada. Fórmula en fila ${filaDatos + 1}. Cópiala hacia abajo.`, true);
                }
    
                document.getElementById("col-nombre").value = "";
                document.getElementById("col-formula").value = "";
                await analizarLibro();
            });
        } catch (e) {
            feedback("❌ Error: " + (e.message || JSON.stringify(e)), false);
            console.error("ERROR COMPLETO:", e);
        }
    },

    // 3. MOSTRAR SELECTOR DE DUPLICADOS
    mostrarSelectorDupes: () => {
        const select = document.getElementById("select-columna");
        select.innerHTML = "";

        STATE.headers.forEach((h, i) => {
            const opt = document.createElement("option");
            opt.value = h;
            opt.innerText = h;
            select.appendChild(opt);
        });

        document.getElementById("bloque-dupes").style.display = "block";
        feedback("Selecciona la columna y pulsa 'Validar ahora'.", true);
    },

    // 4. EJECUTAR VALIDACIÓN DE DUPLICADOS
    ejecutarDuplicados: async () => {
        const select = document.getElementById("select-columna");
        const nombreColumna = select.value;

        try {
            await Excel.run(async (context) => {
                const hoja = context.workbook.worksheets.getActiveWorksheet();
                let rangoCol;

                if (STATE.type === "tabla") {
                    const tabla = hoja.tables.getItem(STATE.tableName);
                    rangoCol = tabla.columns.getItem(nombreColumna).getDataBodyRange();
                } else {
                    const usado = hoja.getUsedRange();
                    usado.load("rowCount, columnCount, columnIndex, values");
                    await context.sync();

                    const encabezados = usado.values[0].map(h => String(h).trim());
                    const idxRelativo = encabezados.findIndex(h => h === nombreColumna);
                    
                    if (idxRelativo === -1) {
                        feedback(`No se encontró la columna '${nombreColumna}'.`, false);
                        return;
                    }

                    const idxAbsoluto = usado.columnIndex + idxRelativo;
                    rangoCol = hoja.getRangeByIndexes(1, idxAbsoluto, usado.rowCount - 1, 1);
                }

                rangoCol.load("values");
                await context.sync();

                const valores = rangoCol.values.flat();
                const vistos = new Set();
                const duplicados = new Set();

                valores.forEach(v => {
                    const valStr = String(v).trim();
                    if (valStr !== "" && valStr !== "null" && valStr !== "undefined") {
                        if (vistos.has(valStr)) duplicados.add(valStr);
                        else vistos.add(valStr);
                    }
                });

                if (duplicados.size === 0) {
                    feedback(`No hay duplicados en '${nombreColumna}'.`, true);
                    return;
                }

                // CORRECCIÓN: solo cambiar color de fondo, NO el de fuente
                for (let i = 0; i < valores.length; i++) {
                    const valStr = String(valores[i]).trim();
                    if (duplicados.has(valStr)) {
                        rangoCol.getCell(i, 0).format.fill.color = "#FFC7CE";
                        // No cambiamos font.color para evitar problemas al limpiar
                    }
                }

                feedback(`${duplicados.size} valores duplicados resaltados en '${nombreColumna}'.`, true);
            });
        } catch (e) {
            feedback("Error: " + e.message, false);
        }
    },

    // 5. QUITAR RESALTADO (CORREGIDO)
    quitarResaltado: async () => {
        const select = document.getElementById("select-columna");
        const nombreColumna = select.value;

        try {
            await Excel.run(async (context) => {
                const hoja = context.workbook.worksheets.getActiveWorksheet();
                let rangoCol;

                if (STATE.type === "tabla") {
                    const tabla = hoja.tables.getItem(STATE.tableName);
                    rangoCol = tabla.columns.getItem(nombreColumna).getDataBodyRange();
                } else {
                    const usado = hoja.getUsedRange();
                    usado.load("rowCount, columnCount, columnIndex, values");
                    await context.sync();

                    const encabezados = usado.values[0].map(h => String(h).trim());
                    const idxRelativo = encabezados.findIndex(h => h === nombreColumna);
                    const idxAbsoluto = usado.columnIndex + idxRelativo;
                    rangoCol = hoja.getRangeByIndexes(1, idxAbsoluto, usado.rowCount - 1, 1);
                }

                // CORRECCIÓN: solo limpiar fill, no tocar font
                rangoCol.format.fill.clear();
                await context.sync();

                feedback(`Resaltado quitado de '${nombreColumna}'.`, true);
            });
        } catch (e) {
            feedback("Error: " + e.message, false);
        }
    },

    // 6. FORMATO CONDICIONAL
    formatoCondicional: async () => {
        try {
            await Excel.run(async (context) => {
                const hoja = context.workbook.worksheets.getActiveWorksheet();
                let aplicadas = 0;

                const aplicarDataBar = async (rango) => {
                    try {
                        const cf = rango.format.conditionalFormats.add(Excel.ConditionalFormatType.dataBar);
                        cf.dataBar.barColor = "#0078d4";
                        return true;
                    } catch (e) { return false; }
                };

                if (STATE.type === "tabla") {
                    const tabla = hoja.tables.getItem(STATE.tableName);
                    if (tabla.rows.count === 0) { feedback("Tabla vacía.", false); return; }

                    for (let i = 0; i < tabla.columns.count; i++) {
                        const col = tabla.columns.getItemAt(i).getDataBodyRange();
                        col.load("values");
                        await context.sync();

                        const valores = col.values.flat().filter(v => v !== "" && v !== null);
                        const numericos = valores.filter(v => typeof v === 'number' || (!isNaN(parseFloat(v)) && isFinite(v)));
                        if (numericos.length > valores.length * 0.5) {
                            if (await aplicarDataBar(col)) aplicadas++;
                        }
                    }
                } else {
                    for (let i = 0; i < STATE.headers.length; i++) {
                        const absoluteColIdx = STATE.startCol + i;
                        const col = hoja.getRangeByIndexes(1, absoluteColIdx, STATE.nextRow - 1, 1);
                        col.load("values");
                        await context.sync();

                        const valores = col.values.flat().filter(v => v !== "" && v !== null);
                        const numericos = valores.filter(v => typeof v === 'number' || (!isNaN(parseFloat(v)) && isFinite(v)));
                        if (numericos.length > valores.length * 0.5) {
                            if (await aplicarDataBar(col)) aplicadas++;
                        }
                    }
                }

                if (aplicadas > 0) {
                    feedback(`Barras de datos aplicadas a ${aplicadas} columna(s).`, true);
                } else {
                    feedback("No se detectaron columnas numéricas.", false);
                }
            });
        } catch (e) {
            feedback("Error: " + e.message, false);
        }
    },

    // 7. EXPORTAR CSV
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

                const csv = datos.map(row => row.map(cell => `"${String(cell).replace(/"/g, '""')}"`).join(";")).join("\n");
                const blob = new Blob(["\ufeff" + csv], { type: "text/csv;charset=utf-8;" });
                const url = URL.createObjectURL(blob);
                const link = document.createElement("a");
                link.href = url;
                link.download = `export_${STATE.tableName || "datos"}_${Date.now()}.csv`;
                link.click();
                feedback("CSV descargado.", true);
            });
        } catch (e) {
            feedback("Error: " + e.message, false);
        }
    },

    // 8. RESALTAR STOCK BAJO
    resaltarStockBajo: async () => {
        try {
            await Excel.run(async (context) => {
                const hoja = context.workbook.worksheets.getActiveWorksheet();
                const idxStock = STATE.headers.findIndex(h => h.toLowerCase().includes("stock"));
                if (idxStock === -1) {
                    feedback("No se encontró columna 'Stock'.", false);
                    return;
                }

                let rangoCol;
                if (STATE.type === "tabla") {
                    const tabla = hoja.tables.getItem(STATE.tableName);
                    rangoCol = tabla.columns.getItemAt(idxStock).getDataBodyRange();
                } else {
                    const absoluteColIdx = STATE.startCol + idxStock;
                    rangoCol = hoja.getRangeByIndexes(1, absoluteColIdx, STATE.nextRow - 1, 1);
                }

                const regla = rangoCol.format.conditionalFormats.addExcelCellIsRule(
                    Excel.ConditionalFormatOperator.lessThan,
                    ["10"],
                    null,
                    { color: "#FF0000" }
                );
                feedback("Stock bajo (<10) resaltado.", true);
            });
        } catch (e) {
            feedback("Error: " + e.message, false);
        }
    },

    // 9. LIMPIAR FORMATO
    limpiarFormato: async () => {
        try {
            await Excel.run(async (context) => {
                const rango = context.workbook.getSelectedRange();
                rango.format.clear();
                feedback("Formato limpiado.", true);
            });
        } catch (e) {
            feedback("Error: " + e.message, false);
        }
    },

    // 10. LISTAR HOJAS
    listarHojas: async () => {
        try {
            await Excel.run(async (context) => {
                const hojas = context.workbook.worksheets;
                hojas.load("items/name");
                await context.sync();
                const nombres = hojas.items.map(h => h.name).join(", ");
                feedback("Hojas: " + nombres, true);
            });
        } catch (e) {
            feedback("Error: " + e.message, false);
        }
    }
};

// ====== UTILIDAD ======
function feedback(msg, ok) {
    const s = document.getElementById("estado");
    s.innerText = (ok ? "✅ " : "❌ ") + msg;
    s.style.color = ok ? "#107c10" : "#a80000";
    setTimeout(() => { s.innerText = ""; }, 5000);
}
