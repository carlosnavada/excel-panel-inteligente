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

            const headersLower = headers.map(h => h.toLowerCase());
            const tiene = (...keys) => keys.some(k => headersLower.includes(k));

            let profile = "generico";
            if (tiene("importe", "iva", "cliente", "total", "base", "factura")) profile = "factura";
            else if (tiene("stock", "referencia", "sku", "cantidad", "ubicacion")) profile = "inventario";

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

            STATE.profile = profile;
            STATE.type = type;
            STATE.tableName = tableName;
            STATE.headers = headers;
            STATE.nextRow = nextRow;
            STATE.tablaRef = tablaRef;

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

    // 2. AÑADIR COLUMNA PERSONALIZADA
    anadirColumna: async () => {
        const nombre = document.getElementById("col-nombre").value.trim();
        const formula = document.getElementById("col-formula").value.trim();
        const posicion = document.getElementById("col-posicion").value;
    
        if (!nombre) { feedback("Introduce un nombre para la columna.", false); return; }
        if (!formula) { feedback("Introduce una fórmula.", false); return; }
    
        try {
            await Excel.run(async (context) => {
                const hoja = context.workbook.worksheets.getActiveWorksheet();
    
                if (STATE.type === "tabla") {
                    const tabla = hoja.tables.getItem(STATE.tableName);
                    try {
                        tabla.columns.getItem(nombre);
                        await context.sync();
                        feedback(`La columna '${nombre}' ya existe.`, false);
                        return;
                    } catch (e) { /* No existe */ }
    
                    const nuevaCol = tabla.columns.add(nombre, null);
                    await context.sync();
    
                    if (tabla.rows.count > 0) {
                        nuevaCol.getDataBodyRange().getCell(0, 0).formula = formula;
                        await context.sync();
                        feedback(`Columna '${nombre}' añadida. Fórmula copiada automáticamente.`, true);
                    } else {
                        feedback(`Columna '${nombre}' creada. Tabla vacía.`, true);
                    }
                } else {
                    // RANGOS
                    const usado = hoja.getUsedRange();
                    usado.load("columnCount, rowCount");
                    await context.sync();
    
                    let colIdx;
                    if (posicion === "final") {
                        colIdx = STATE.startCol + usado.columnCount;
                    } else {
                        colIdx = STATE.startCol + parseInt(posicion) + 1;
                        const colARellenar = hoja.getRangeByIndexes(0, colIdx, 1, 1).getEntireColumn();
                        colARellenar.insert(Excel.InsertShiftDirection.right);
                        await context.sync();
                    }
    
                    // Escribir encabezado
                    hoja.getCell(0, colIdx).values = [[nombre]];
                    hoja.getCell(0, colIdx).format.font.bold = true;
                    await context.sync();
    
                    // CORRECCIÓN: escribir fórmula directamente, sin depender de rowCount
                    try {
                        const celdaFormula = hoja.getCell(1, colIdx);
                        celdaFormula.formula = formula;
                        await context.sync();
                        feedback(`Columna '${nombre}' insertada. Fórmula en fila 2.`, true);
                    } catch (e) {
                        feedback(`Columna '${nombre}' creada, pero no hay fila 2 para la fórmula. Inserta la fórmula manualmente.`, true);
                    }
                }
    
                document.getElementById("col-nombre").value = "";
                document.getElementById("col-formula").value = "";
                await analizarLibro();
            });
        } catch (e) {
            feedback("Error al crear columna: " + e.message + ". Recuerda: formato inglés (IFS, coma, punto decimal).", false);
        }
    },

    // 3. MOSTRAR SELECTOR DE DUPLICADOS
    mostrarSelectorDupes: () => {
        const select = document.getElementById("select-columna");
        select.innerHTML = "";

        STATE.headers.forEach((h, i) => {
            const opt = document.createElement("option");
            opt.value = h; // CORRECCIÓN: guardamos el NOMBRE, no el índice
            opt.innerText = h;
            select.appendChild(opt);
        });

        document.getElementById("bloque-dupes").style.display = "block";
        feedback("Selecciona la columna y pulsa 'Validar ahora'.", true);
    },

    // 4. EJECUTAR VALIDACIÓN DE DUPLICADOS (CORREGIDO: busca por nombre)
    ejecutarDuplicados: async () => {
        const select = document.getElementById("select-columna");
        const nombreColumna = select.value; // Ahora es el nombre, no el índice

        try {
            await Excel.run(async (context) => {
                const hoja = context.workbook.worksheets.getActiveWorksheet();
                let rangoCol;

                if (STATE.type === "tabla") {
                    const tabla = hoja.tables.getItem(STATE.tableName);
                    // Buscar la columna por nombre (siempre actualizado)
                    rangoCol = tabla.columns.getItem(nombreColumna).getDataBodyRange();
                } else {
                    // CORRECCIÓN: buscar el índice absoluto actual del encabezado
                    const usado = hoja.getUsedRange();
                    usado.load("rowCount, columnCount, columnIndex, values");
                    await context.sync();

                    const encabezados = usado.values[0].map(h => String(h).trim());
                    const idxRelativo = encabezados.findIndex(h => h === nombreColumna);
                    
                    if (idxRelativo === -1) {
                        feedback(`No se encontró la columna '${nombreColumna}' en la hoja.`, false);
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

                for (let i = 0; i < valores.length; i++) {
                    const valStr = String(valores[i]).trim();
                    if (duplicados.has(valStr)) {
                        rangoCol.getCell(i, 0).format.fill.color = "#FFC7CE";
                        rangoCol.getCell(i, 0).format.font.color = "#9C0006";
                    }
                }

                feedback(`${duplicados.size} valores duplicados resaltados en '${nombreColumna}'.`, true);
            });
        } catch (e) {
            feedback("Error: " + e.message, false);
        }
    },

    // 5. QUITAR RESALTADO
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
    
                // CORRECCIÓN: limpiar fill y restaurar color de fuente a "automático"
                rangoCol.format.fill.clear();
                rangoCol.format.font.color = ""; // cadena vacía = color automático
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
