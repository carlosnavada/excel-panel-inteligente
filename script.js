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

function transformarFormulaFila(f, nombres, idxAbsolutos, fila) {
    return f.replace(/\[@([^\]]+)\]/g, (m, nombre) => {
        const i = nombres.findIndex(n => n.toLowerCase() === nombre.toLowerCase());
        if (i === -1) return m;
        return indiceALetraCol(idxAbsolutos[i]) + fila;
    });
}

function detectarFilaBaseFormula(formula, fallbackFila = 2) {
    // Quita literales entre comillas para no confundir texto con celdas
    const sinLiterales = String(formula || "").replace(/"[^"]*"/g, "");
    // Busca referencias relativas tipo C2, AA10, $C2 (excluyendo filas fijadas con $C$2 o C$2)
    const regex = /(^|[^A-Z0-9_.$!])(\$?[A-Z]{1,3})(\d+)(?![A-Z0-9_.$(])/gi;
    let match;
    while ((match = regex.exec(sinLiterales)) !== null) {
        const fila = parseInt(match[3], 10);
        if (!Number.isNaN(fila) && fila >= 1) {
            return fila;
        }
    }
    return fallbackFila;
}

function desplazarFormulaRango(formula, nombres, idxAbsolutos, filaDestino, filaBase = null) {
    let f = transformarFormulaFila(formula, nombres, idxAbsolutos, filaDestino);
    const base = (typeof filaBase === "number" && !Number.isNaN(filaBase))
        ? filaBase
        : detectarFilaBaseFormula(f, filaDestino);
    const deltaFila = filaDestino - base;
    if (deltaFila === 0) return f;

    // 1. Proteger literales entre comillas dobles
    const literales = [];
    f = f.replace(/"[^"]*"/g, (match) => {
        literales.push(match);
        return `__LIT_${literales.length - 1}__`;
    });

    // 2. Desplazar referencias A1 relativas sin depender de lookbehind
    f = f.replace(/(^|[^A-Z0-9_.$!])(\$?[A-Z]{1,3})(\$?)(\d+)(?![A-Z0-9_.$(])/gi, (match, prefijo, colPart, rowLock, rowNum) => {
        if (rowLock === "$") return match;
        const nuevaFila = parseInt(rowNum, 10) + deltaFila;
        if (nuevaFila < 1) return match;
        return `${prefijo}${colPart}${rowLock}${nuevaFila}`;
    });

    // 3. Restaurar literales
    return f.replace(/__LIT_(\d+)__/g, (_, i) => literales[Number(i)]);
}

// ====== CONFIGURACIÓN DE HERRAMIENTAS ======
const HERRAMIENTAS = [
    { id: "dupes", label: "🔍 Validar duplicados", profiles: ["factura", "inventario"], action: "mostrarSelectorDupes" },
    { id: "cond", label: "🎨 Formato condicional (Barras de datos)", profiles: ["factura", "inventario"], action: "formatoCondicional" },
    { id: "csv", label: "📤 Exportar a CSV", profiles: ["factura", "inventario"], action: "exportarCSV" },
    { id: "stock_bajo", label: "⚠️ Resaltar stock bajo (<10)", profiles: ["inventario"], action: "resaltarStockBajo" },
    { id: "limpiar", label: "🧹 Limpiar formato selección", profiles: ["generico", "factura", "inventario"], action: "limpiarFormato" },
    { id: "hojas", label: "📑 Listar hojas", profiles: ["generico", "factura", "inventario"], action: "listarHojas" }
];

// ====== INICIALIZACIÓN ======
Office.onReady((info) => {
    if (info.host === Office.HostType.Excel) {
        analizarLibro();
    }
});

// ====== ANÁLISIS ======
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
                    console.log("✅ Tabla detectada:", tableName);

                    try {
                        const cols = tablaRef.columns;
                        cols.load("items/name");
                        await context.sync();
                        headers = cols.items.map(c => c.name);
                        console.log("📋 Columnas:", headers);
                    } catch (e) {
                        console.warn("⚠️ Falló columns, intentando fallback:", e.message);
                        const hr = tablaRef.getHeaderRowRange();
                        hr.load("values");
                        await context.sync();
                        headers = hr.values[0].map(h => String(h).trim()).filter(h => h !== "");
                    }

                    try {
                        const bodyRange = tablaRef.getRangeBetweenHeaderAndTotal();
                        bodyRange.load("rowCount");
                        await context.sync();
                        STATE.nextRow = bodyRange.rowCount + 1;
                    } catch (e) {
                        STATE.nextRow = 1;
                    }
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
        inp.name = `inp-${i}`;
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
                await context.sync();
            });
        } catch (e) {
            feedback("Error: " + e.message, false);
        }
    },

    // 2. AÑADIR COLUMNA PERSONALIZADA
    anadirColumna: async () => {
        const nombre = document.getElementById("col-nombre").value.trim();
        const formulaRaw = document.getElementById("col-formula").value.trim();
        const posicion = document.getElementById("col-posicion").value;
    
        if (!nombre) { feedback("Introduce un nombre para la columna.", false); return; }
        if (!formulaRaw) { feedback("Introduce una fórmula.", false); return; }
        const formula = formulaRaw.startsWith("=") ? formulaRaw : "=" + formulaRaw;
    
        try {
            await Excel.run(async (context) => {
                const hoja = context.workbook.worksheets.getActiveWorksheet();
    
                if (STATE.type === "tabla") {
                    const tabla = hoja.tables.getItem(STATE.tableName);
                    const cols = tabla.columns;
                    cols.load("items/name, count");
                    await context.sync();
    
                    if (cols.items.some(c => c.name.toLowerCase() === nombre.toLowerCase())) {
                        feedback(`La columna '${nombre}' ya existe en la tabla.`, false);
                        return;
                    }
    
                    // Calcular índice de inserción (0-based dentro de la tabla)
                    let indexInsert = undefined; // undefined = al final
                    if (posicion !== "final") {
                        const idxBase = parseInt(posicion, 10);
                        if (!Number.isNaN(idxBase)) {
                            indexInsert = Math.min(idxBase + 1, cols.items.length);
                        }
                    }
    
                    const nuevaCol = tabla.columns.add(indexInsert, undefined, nombre);
                    await context.sync();
    
                    // Recargar cabeceras y cuerpo
                    const header = tabla.getHeaderRowRange();
                    header.load("values, columnIndex");
                    const body = nuevaCol.getDataBodyRange();
                    body.load("rowCount, rowIndex");
                    await context.sync();
    
                    if (body.rowCount > 0) {
                        const nombres = header.values[0].map(h => String(h).trim());
                        const idxAbsolutos = nombres.map((_, i) => header.columnIndex + i);
                        const filaInicio = body.rowIndex + 1;
                        const usaEstructurada = /\[@[^\]]+\]/.test(formula);
                    
                        if (usaEstructurada) {
                            try {
                                // Intenta propagar como columna calculada de tabla
                                body.formulas = Array.from({ length: body.rowCount }, () => [formula]);
                                await context.sync();
                                return;
                            } catch (_) {
                                // Si Excel rechaza la notación estructurada en bloque, cae al fallback por fila
                            }
                        }
                    
                        const formulasCol = [];
                        for (let i = 0; i < body.rowCount; i++) {
                            formulasCol.push([transformarFormulaFila(formula, nombres, idxAbsolutos, filaInicio + i)]);
                        }
                        body.formulas = formulasCol;
                        await context.sync();
                    }
    
                    feedback(`✅ Columna '${nombre}' añadida a la tabla '${STATE.tableName}'.`, true);
               } else {
                    // RANGOS (fórmula transformada y desplazada en todas las filas + fallback seguro)
                    if (STATE.headers.some(h => h.toLowerCase() === nombre.toLowerCase())) {
                        feedback(`La columna '${nombre}' ya existe en el rango.`, false);
                        return;
                    }

                    const usado = hoja.getUsedRange();
                    usado.load("columnCount, rowCount, rowIndex, columnIndex");
                    await context.sync();

                    const filaCabecera = usado.rowIndex;
                    const filaDatos = usado.rowIndex + 1;

                    let colIdx = posicion === "final"
                        ? usado.columnIndex + usado.columnCount
                        : usado.columnIndex + parseInt(posicion, 10) + 1;

                    if (posicion !== "final") {
                        hoja.getRangeByIndexes(0, colIdx, 1, 1).getEntireColumn().insert(Excel.InsertShiftDirection.right);
                        await context.sync();
                    }

                    const celdaCab = hoja.getCell(filaCabecera, colIdx);
                    celdaCab.values = [[nombre]];
                    celdaCab.format.font.bold = true;

                    const headerRange = hoja.getRangeByIndexes(filaCabecera, usado.columnIndex, 1, usado.columnCount + 1);
                    headerRange.load("values, columnIndex");
                    await context.sync();

                    const nombres = headerRange.values[0].map(h => String(h).trim());
                    const idxAbsolutos = nombres.map((_, i) => headerRange.columnIndex + i);

                    const numFilasDatos = Math.max(1, usado.rowCount - 1);
                    const rangoDatos = hoja.getRangeByIndexes(filaDatos, colIdx, numFilasDatos, 1);

                    // Detecta automáticamente la primera fila citada en la fórmula (con fallback a filaDatos + 1)
                    const filaBase = detectarFilaBaseFormula(formula, filaDatos + 1);
                    const formulasCol = [];

                    for (let i = 0; i < numFilasDatos; i++) {
                        const filaExcel = filaDatos + 1 + i;
                        const f = desplazarFormulaRango(formula, nombres, idxAbsolutos, filaExcel, filaBase);
                        formulasCol.push([f]);
                    }

                    console.log("DEBUG RANGO formulasCol:", { filaBase, numFilasDatos, formulasCol });

                    try {
                        rangoDatos.formulas = formulasCol;
                        await context.sync();
                        feedback(`✅ Columna '${nombre}' insertada con fórmula en ${numFilasDatos} fila(s).`, true);
                    } catch (eFormula) {
                        console.warn("⚠️ Falló formulas en bloque en rango, reintentando fila a fila:", eFormula.message);
                        let aplicadas = 0;
                        for (let i = 0; i < numFilasDatos; i++) {
                            try {
                                rangoDatos.getCell(i, 0).formulas = [formulasCol[i]];
                                await context.sync();
                                aplicadas++;
                            } catch (_) {
                                // Si Excel rechaza la fórmula en una fila concreta (p. ej. por idioma/sintaxis)
                            }
                        }
                        if (aplicadas > 0) {
                            feedback(`⚠️ Columna '${nombre}' creada; fórmula aplicada en ${aplicadas}/${numFilasDatos} fila(s).`, true);
                        } else {
                            feedback(`⚠️ Columna '${nombre}' creada, pero Excel rechazó la fórmula (${eFormula.message}).`, false);
                        }
                    }
                }
    
                document.getElementById("col-nombre").value = "";
                document.getElementById("col-formula").value = "";
                await analizarLibro();
            });
        } catch (e) {
            console.error("ERROR anadirColumna:", e);
            feedback("❌ Error al añadir columna: " + (e.message || JSON.stringify(e)), false);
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

                for (let i = 0; i < valores.length; i++) {
                    const valStr = String(valores[i]).trim();
                    if (duplicados.has(valStr)) {
                        rangoCol.getCell(i, 0).format.fill.color = "#FFC7CE";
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

                const esFechaFormato = (fmt) => {
                    if (!fmt || typeof fmt !== "string") return false;
                    const limpio = fmt.replace(/"[^"]*"/g, "").toLowerCase();
                    return /[dmyh]/.test(limpio) && !limpio.includes("0.00");
                };

                const esColumnaExcluida = (header, formats2D) => {
                    const h = String(header || "").toLowerCase().trim();
                    if (/^(n[º°]?|nro|num|número|numero|id|cod|código|codigo)\b/.test(h)) return true;
                    if (/\b(fecha|f\.?\s*nac|vencimiento|cobro|emisión|emision)\b/.test(h)) return true;
                    const fmts = formats2D.flat().filter(Boolean);
                    return fmts.length > 0 && fmts.every(esFechaFormato);
                };

                const esMayormenteNumerica = (valores2D) => {
                    const valores = valores2D.flat().filter(v => v !== "" && v !== null && v !== undefined);
                    if (valores.length === 0) return false;
                    const num = valores.filter(v => typeof v === "number" || (!isNaN(Number(v)) && isFinite(Number(v))));
                    return num.length > valores.length * 0.5;
                };

                const aplicarDataBar = async (rango) => {
                    const cf = rango.conditionalFormats.add(Excel.ConditionalFormatType.dataBar);
                    cf.dataBar.positiveFormat.fillColor = "#0078d4";
                    cf.dataBar.negativeFormat.fillColor = "#d13438";
                    cf.dataBar.showDataBarOnly = false;
                    await context.sync();
                };

                if (STATE.type === "tabla") {
                    const tabla = hoja.tables.getItem(STATE.tableName);
                    tabla.rows.load("count");
                    tabla.columns.load("items/name");
                    await context.sync();

                    if (tabla.rows.count === 0) { feedback("Tabla vacía.", false); return; }

                    for (let i = 0; i < tabla.columns.items.length; i++) {
                        const colObj = tabla.columns.items[i];
                        const dataBody = colObj.getDataBodyRange();
                        dataBody.load("values, numberFormat");
                        await context.sync();

                        if (esColumnaExcluida(colObj.name, dataBody.numberFormat)) continue;

                        if (esMayormenteNumerica(dataBody.values)) {
                            try {
                                await aplicarDataBar(dataBody);
                                aplicadas++;
                            } catch (e) {
                                console.warn(`No se pudo aplicar DataBar en columna ${i}:`, e.message);
                            }
                        }
                    }
                } else {
                    const numFilas = Math.max(0, STATE.nextRow - 1);
                    if (numFilas === 0) { feedback("Sin filas de datos.", false); return; }

                    for (let i = 0; i < STATE.headers.length; i++) {
                        const col = hoja.getRangeByIndexes(1, STATE.startCol + i, numFilas, 1);
                        col.load("values, numberFormat");
                        await context.sync();

                        if (esColumnaExcluida(STATE.headers[i], col.numberFormat)) continue;

                        if (esMayormenteNumerica(col.values)) {
                            try {
                                await aplicarDataBar(col);
                                aplicadas++;
                            } catch (e) {
                                console.warn(`No se pudo aplicar DataBar en columna ${i}:`, e.message);
                            }
                        }
                    }
                }

                if (aplicadas > 0) {
                    feedback(`Barras de datos aplicadas a ${aplicadas} columna(s).`, true);
                } else {
                    feedback("No se detectaron columnas numéricas aplicables.", false);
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

                const regla = rangoCol.conditionalFormats.add(Excel.ConditionalFormatType.cellValue);
                regla.cellValue.rule = {
                    formula1: "10",
                    operator: Excel.ConditionalCellValueOperator.lessThan
                };
                regla.cellValue.format.font.color = "#FF0000";

                await context.sync();
                feedback("Stock bajo (<10) resaltado.", true);
            });
        } catch (e) {
            feedback("Error: " + e.message, false);
        }
    },

    // 9. LIMPIAR FORMATO (automático en tabla o rango; sin depender de selección)
    limpiarFormato: async () => {
        try {
            await Excel.run(async (context) => {
                const hoja = context.workbook.worksheets.getActiveWorksheet();
                const tablas = hoja.tables;
                tablas.load("items/name");
                await context.sync();

                if (STATE.type === "tabla" && STATE.tableName) {
                    const tabla = hoja.tables.getItem(STATE.tableName);
                    const cuerpo = tabla.getDataBodyRange();
                    const total = tabla.getRange();

                    cuerpo.conditionalFormats.clearAll();
                    total.conditionalFormats.clearAll();
                    await context.sync();

                    cuerpo.clear(Excel.ClearApplyTo.formats);
                    await context.sync();

                    feedback("Formato y reglas condicionales limpiados en la tabla.", true);
                    return;
                }

                if (tablas.items.length > 0) {
                    const tabla = tablas.items[0];
                    const cuerpo = tabla.getDataBodyRange();
                    cuerpo.conditionalFormats.clearAll();
                    tabla.getRange().conditionalFormats.clearAll();
                    await context.sync();

                    cuerpo.clear(Excel.ClearApplyTo.formats);
                    await context.sync();

                    feedback("Formato y reglas condicionales limpiados en la tabla detectada.", true);
                    return;
                }

                // Rango sin tabla
                try {
                    const usado = hoja.getUsedRange();
                    usado.load("rowCount");
                    await context.sync();

                    usado.conditionalFormats.clearAll();
                    await context.sync();

                    usado.clear(Excel.ClearApplyTo.formats);
                    await context.sync();

                    feedback("Formato y reglas condicionales limpiados en el rango.", true);
                } catch (_) {
                    const sel = context.workbook.getSelectedRange();
                    sel.conditionalFormats.clearAll();
                    sel.clear(Excel.ClearApplyTo.formats);
                    await context.sync();
                    feedback("Formato limpiado en la selección actual.", true);
                }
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

    // ====== 📢 TELEGRAM ======
    TG_PROXY_URL: 'https://telegram-proxy-excel.navarrored.workers.dev',
    
    _getTelegramKey: () => {
      const guardada = localStorage.getItem('tg_access_key');
      const input = document.getElementById('tg-access-key');
      return (input && input.value.trim()) ? input.value.trim() : guardada;
    },
    
    guardarTelegramKey: () => {
      const input = document.getElementById('tg-access-key');
      const key = input.value.trim();
      if (!key) { feedback('Pega primero la ACCESS_KEY.', false); return; }
      localStorage.setItem('tg_access_key', key);
      input.value = '';
      input.placeholder = '✅ Clave guardada (oculta)';
      feedback('ACCESS_KEY guardada en este navegador.', true);
    },
    
    cargarTelegram: async () => {
      const key = acciones._getTelegramKey();
      const out = document.getElementById('telegram-resultados');
      if (!key) { out.innerText = '⚠️ Primero guarda tu ACCESS_KEY arriba.'; return; }
      
      out.innerText = '⏳ Conectando con Telegram...';
      try {
        const r = await fetch(acciones.TG_PROXY_URL, {
          method: 'POST',
          headers: {
            'Content-Type': 'application/json',
            'Authorization': 'Bearer ' + key
          },
          body: JSON.stringify({ method: 'getUpdates', params: { timeout: 5, allowed_updates: ['message'] } })
        });
        const j = await r.json();
        
        if (!j.ok) {
          out.innerText = '❌ Error API: ' + JSON.stringify(j);
          return;
        }
        if (!j.result || j.result.length === 0) {
          out.innerText = '📭 No hay mensajes nuevos.\n\n💡 Abre Telegram, busca @mi_panel_excel_bot y envíale un mensaje. Luego vuelve a pulsar "Cargar mensajes".';
          return;
        }
        
        const textos = j.result.map(u => {
          const m = u.message;
          if (!m) return null;
          const de = m.from?.first_name || m.from?.username || '?';
          const texto = m.text || (m.photo ? '📷 [foto]' : '(contenido no texto)');
          const fecha = new Date(m.date * 1000).toLocaleString('es-ES');
          return `👤 ${de}  [${fecha}]\n   ${texto}`;
        }).filter(Boolean).join('\n\n');
        
        out.innerText = `✅ ${j.result.length} mensaje(s):\n\n${textos}`;
      } catch (e) {
        out.innerText = '❌ Error de red: ' + e.message + '\n\nRevisa tu VPN/Internet.';
      }
    },
    
    enviarTelegram: async () => {
      const key = acciones._getTelegramKey();
      const input = document.getElementById('tg-envio');
      const out = document.getElementById('telegram-resultados');
      const texto = input.value.trim();
      if (!key) { out.innerText = '⚠️ Primero guarda tu ACCESS_KEY.'; return; }
      if (!texto) { out.innerText = '⚠️ Escribe un mensaje.'; return; }
      
      out.innerText = '⏳ Enviando...';
      try {
        // Primero necesitamos el chat_id del usuario. Lo obtenemos de getUpdates
        const r1 = await fetch(acciones.TG_PROXY_URL, {
          method: 'POST',
          headers: {
            'Content-Type': 'application/json',
            'Authorization': 'Bearer ' + key
          },
          body: JSON.stringify({ method: 'getUpdates', params: {} })
        });
        const j1 = await r1.json();
        
        let chatId = null;
        if (j1.ok && j1.result && j1.result.length > 0) {
          const ultimo = j1.result[j1.result.length - 1];
          chatId = ultimo.message?.chat?.id;
        }
        
        if (!chatId) {
          out.innerText = '⚠️ No hay chat activo.\n\n💡 Abre Telegram, busca @mi_panel_excel_bot y envíale un mensaje primero (ej: "hola"). Luego vuelve a intentar.';
          return;
        }
        
        const r2 = await fetch(acciones.TG_PROXY_URL, {
          method: 'POST',
          headers: {
            'Content-Type': 'application/json',
            'Authorization': 'Bearer ' + key
          },
          body: JSON.stringify({
            method: 'sendMessage',
            params: { chat_id: chatId, text: texto }
          })
        });
        const j2 = await r2.json();
        
        if (j2.ok) {
          out.innerText = `✅ Mensaje enviado al chat ${chatId}:\n"${texto}"`;
          input.value = '';
        } else {
          out.innerText = '❌ Error al enviar: ' + JSON.stringify(j2);
        }
      } catch (e) {
        out.innerText = '❌ Error: ' + e.message;
      }
    },
    
    limpiarTelegram: () => {
      document.getElementById('telegram-resultados').innerText = '⏳ Sin datos aún. Pulsa "Cargar mensajes".';
      document.getElementById('tg-envio').value = '';
    }
};

// ====== UTILIDAD ======
function feedback(msg, ok) {
    const s = document.getElementById("estado");
    s.innerText = (ok ? "✅ " : "❌ ") + msg;
    s.style.color = ok ? "#107c10" : "#a80000";
    setTimeout(() => { s.innerText = ""; }, 5000);
}
