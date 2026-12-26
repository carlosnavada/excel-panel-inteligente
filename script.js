// ====== ESTADO GLOBAL ======
const ESTADO = { Perfil: "genérico",
    tipo: null,
    tableName: null,
    encabezados: [],
    nextRow: 0,
    startCol: 0,
    tablaRef: null
};

// ====== HELPERS DE FÓRMULAS ======
índice de funciónALetraCol(idx) {
    Vuelo s = "";
    mientras (idx >= 0) {
        s = String.fromCharCode(65 + (idx % 26)) + s;
        idx = Matemáticas.floor(idx / 26) - 1;
    }
    Regreso s;
}

function transformarFormulaFila(f, nombres, idxAbsolutos, fila) {
    Regreso f.replace(/\[@([^\]]+)\]/g, (m, número) => {
        const i = numbers.findIndex(n => n.toLowerCase() === nombre.toLowerCase());
        si (i === -1) Regreso m;
        Regreso indiceALetraCol(idxAbsolutos[i]) + fila;
    });
}

// ====== CONFIGURACIÓN DE HERRAMIENTAS ======
const HERRAMIENTAS = [
    { id: "Dupes", Etiqueta: "🔍 Validar duplicados", Perfiles: ["factura", "inventario"], Acción: "mostrarSelectorDupes" },
    { id: "cond", Etiqueta: "🎨 Formato condicional (Barras de datos)", Perfiles: ["factura", "inventario"], Acción: "formatoCondicional" },
    { id: "csv", Etiqueta: "📤 Exportar a CSV", Perfiles: ["factura", "inventario"], Acción: "exportarCSV" },
    { id: "stock_bajo", Etiqueta: "⚠️ Resaltar stock bajo (<10)", Perfiles: ["inventario"], Acción: "resaltarStockBajo" },
    { id: "limpiar", Etiqueta: "🧹 Limpiar formato selección", Perfiles: ["genérico", "factura", "inventario"], Acción: "clearFormat" },
    { id: "hojas", Etiqueta: "📑 Listar hojas", Perfiles: ["genérico"], Acción: "listarHojas" }
];

// ====== INICIALIZACIÓN ======
Office.onReady((Info) => {
    si (info.host === Office.HostType.Excel) {
 analyzeBook();
 }
}); // ====== ANÁLISIS ======
asíncrono function analizarLibro() {
    Prueba {
        espera Excel.run(asíncrono (contexto) => { const hoja = context.workbook.worksheets.getActiveWorksheet();
            hoja.load("nombre");
            espera context.sync();

            Vuelo encabezados = []; Vuelo tipo = "rango";
            Vuelo tableName = null;
            Vuelo tablaRef = null;

            // 1. Detectar tabla
            Prueba {
                const tablas = hoja.tables;
                tablas.load("items");
                espera context.sync();

                si (tablas.items.length > 0) {
 tipo = "tabla";
                    tablaRef = tablas.items[0];
                    tableName = tablaRef.name;
                    consola.log("✅ Tabla detectada:", tableName);

                    // Cargar columnas
                    Prueba {
                        const cols = tablaRef.columns;
                        cols.load("elementos/nombre");
                        espera context.sync();
 encabezados = cols.items.map(c => c.name);
                        consola.log("📋 Columnas:", encabezados);
 } Atrapa (e) {
                        consola.warn("⚠️ Columnas falló, reserva getHeaderRowRange:", e.message);
                        const hr = tablaRef.getHeaderRowRange();
                        hr.load("valores");
                        espera context.sync();
 encabezados = hr.valores[0].map(h => String(h).trim()).filter(h => h !== "");
                    }

                    // Calcular nextRow (con load explícito de rows.count)
                    Prueba {
                        tablaRef.rows.load("count");
                        espera context.sync();
                        STATE.nextRow = tablaRef.rows.count + 1;
                        console.log("📏 Filas de datos:", tablaRef.rows.count);
                    } catch (e) {
                        STATE.nextRow = 1;
                        console.warn("⚠️ No se pudo calcular nextRow:", e.message);
                    }
                }
            } catch (e) {
                console.warn("Error al cargar tablas:", e.message);
            }

            // 2. Si no hay tabla, detectar rango
            si (tipo === "rango") {
                Prueba {
                    const usado = hoja.getUsedRange();
                    usado.load("rowCount, columnCount, columnIndex, values");
                    espera context.sync();

                    si (usado.rowCount >= 1 && usado.columnCount >= 2) {
 encabezados = usado.values[0].map(h => String(h).trim()).filter(h => h !== "");
                        STATE.startCol = usado.columnIndex;
                        STATE.nextRow = usado.rowCount;
                        consola.log("📋 Rango detectado - Columnas:", encabezados);
 }
 } Atrapa (e) {
                    consola.warn("Error al cargar rango:", e.message);
                }
            }

            // 3. Determinar perfil
            const headersLower = headers.map(h => h.toLowerCase());
            const tiene = (... Teclas) => keys.some(k => headersLower.includes(k));

            Vuelo Perfil = "genérico";
            si (tiene("Amount", "Sí", "cliente", "total", "base", "factura"Perfil )) = "factura";
            si no, si (tiene("stock", "referencia", "SKU", "cantidad", "ubicacion"Perfil )) = "inventario";

            // 4. Actualizar estado STATE.profile = perfil;
 STATE.type = tipo;
 STATE.tableName = tableName;
 STATE.headers = headers;
 STATE.tablaRef = tablaRef; consola.log("🎯 Estado final:", { type, tableName, profile, headersCount: headers.length });

            // 5. Renderizar UI renderDiagnostico(hoja.name, encabezados, perfil, tipo, nombreTabla);
 renderFormulario(encabezados);
 renderBotones(perfil);
 actualizarSelectorPosition(encabezados);
 });
 } Atrapa (error) {
        consola.error("Error crítico:", error);
 Feedback("Error al analizar el libro: " + mensaje de error, falso);
    }
}

// ====== RENDERIZADO ======
función renderDiagnostico(hoja, encabezados, perfil, tipo, nombreTabla) {
    const ul = documento.getElementById("lista diagnóstica");
    ul.innerHTML = `
 <li> 📕 Leaf: <b>${leaf}</b></li>
 <li> 🔎 Perfil: <b class="modo">${profile.toUpperCase()}</b></li>
 <li> 📦 Tipo: ${type === 'table' ? 'Table (' + tableName + ')' : 'Range'}</li>
 <li> 🧾 Columnas: ${headers.length > 0 ? headers.join(", ") : 'Ninguno detectado'}</li>
 `;
}

function renderFormulario(headers) {
    const Cuenta = documento.getElementById("campos-form");
    const bloque = documento.getElementById("bloque-form");
    cont.innerHTML = "";

    si (headers.length < 2) {
        bloque.style.display = "ninguno";
        Regreso;
 }

bloque.style.display = "bloquear";
    documento.getElementById("form-origen").textoInterno = 'Campos detectados: ${headers.length}';

headers.forEach((H, yo) => {
        const LBL = documento.createElement("label");
        lbl.innerText = h;
        const INP = documento.createElement("input");
        inp.type = "texto";
        inp.id = 'inp-${i}';
        inp.name = 'inp-${i}';
        inp.placeholder = 'Valor para ${h}';
        cont.appendChild(lbl);
        cont.appendChild(inp);
    });
}

función renderBotones(perfil) {
    const Cuenta = documento.getElementById("contenedor-botones");
    cont.innerHTML = "";
    const título = documento.getElementById("titulo-herramientas");

titulo.innerText = perfil === "factura" ? "💰 Herramientas Facturación" :
 Perfil === "inventario" ? "📦 Herramientas Inventario" : "⚙️ Herramientas Generales";

    const visibles = HERRAMIENTAS.filter(h => h.profiles.includes(profile));

visibles.forEach(Sr. => {
        const BTN = documento.createElement("botón");
        btn.className = "BTN-Secondary";
 btn.innerText = mr.label;
 btn.onclick = () => acciones[herr.action]();
        cont.appendChild(btn);
    });
}

function actualizarSelectorPosicion(headers) {
    const seleccionar = documento.getElementById("col-posicion");
    si (!select) Regreso;
    select.innerHTML = '<option value="final">Al final</option>';

headers.forEach((H, yo) => {
        const OP = documento.createElement("opción");
        opt.value = i;
        opt.innerText = `Después de "${h}"`;
        select.appendChild(opt);
    });
}

// ====== ACCIONES ======
const acciones = {
    // 1. AÑADIR REGISTRO
    anadirRegistro: asíncrono () => {
        const valores = STATE.headers.map((_, yo) => {
            const el = documento.getElementById('inp-${i}');
            Regreso el ? el.value : "";
        });

        si (valores.every(v => v === "")) {
 Feedback("Rellena al menos un campo.", falso);
            Regreso;
        }

        Prueba {
            espera Excel.run(asíncrono (contexto) => { const hoja = context.workbook.worksheets.getActiveWorksheet();

                si (STATE.type === "tabla") {
                    const table = sheet.tables.getItem(STATE.tableName);
 table.addRow(null, [valores]);
                    espera context.sync();
 Feedback(`Registro añadido a tabla '${STATE.tableName}'.`, Cierto);
                } si no, {
                    const rango = hoja.getRangeByIndexes(STATE.nextRow, STATE.startCol, 1, valores.length);
                    rango.values = [valores];
                    espera context.sync();
 STATE.nextRow++;
 Feedback("Registro añadido al rango.", Cierto);
 }

STATE.headers.forEach((_, yo) => {
                    const el = documento.getElementById('inp-${i}');
                    si (el) el.value = "";
                });
            });
        } Atrapa (e) {
 Feedback("Error: " + e.message, falso);
        }
    },

    // 2. AÑADIR COLUMNA PERSONALIZADA (patrón load→sync→add corregido)
    anadirColumna: asíncrono () => {
        const número = documento.getElementById("col-nombre").valor.trim(); const formulaRaw = documento.getElementById("col-formula").valor.trim(); const posicion = documento.getElementById("col-posicion").valor; si (!número) { feedback("Introduce un nombre para la columna.", falso); Regreso; }
        si (!formulaRaw) { feedback("Introduce una fórmula.", falso); Regreso; }
        const formula = formulaRaw.startsWith("=") ? formulaRaw : "=" + formulaRaw;
    
        Prueba {
            espera Excel.run(asíncrono (contexto) => { const hoja = context.workbook.worksheets.getActiveWorksheet();
    
                si (STATE.type === "tabla") {
                    const table = sheet.tables.getItem(STATE.tableName); const cols = tabla.columns;
                    cols.load("elementos/nombre, conteo");
                    espera context.sync();
    
                    si (cols.items.some(c => c.name.toLowerCase() === nombre.toLowerCase())) {
 Feedback(`La columna '${nombre}' ya existe en la tabla.`, falso);
                        Regreso;
                    }
    
                    // Calcular índice de inserción (0-based dentro de la tabla)
                    Vuelo indexInsert = indefinido; indefinido = al final
                    si (posicion !== "final") {
                        const idxBase = ParseInt(posicion, 10);
                        si (!Número.isNaN(idxBase)) {
                            indexInsert = Matemáticas.min(idxBase + 1, columnas.ítems.longitud);
 }
 } const nuevaCol = tabla.columns.add(indexInsert, indefinido, número); espera context.sync();
    
                    // Recargar cabeceras y cuerpo
                    const header = tabla.getHeaderRowRange();
                    header.load("values, columnIndex");
                    const body = nuevaCol.getDataBodyRange();
                    body.load("rowCount, rowIndex");
                    espera context.sync();
    
                    si (body.rowCount > 0) {
                        const números = encabezado.valores[0].map(h => String(h).trim());
                        const idxAbsolutos = nombres.map((_, yo) => header.columnIndex + i);
    
                        // Si la fórmula usa [@Columna], intentamos primero fórmula estructurada en la primera celda
                        // para que Excel propague; si no, escribimos fila a fila con referencia A2, A3...
                        const usaEstructurada = /\[@[^\]]+\]/.test(fórmula); si (usaEstructurada) {
                            Prueba {
                                body.getCell(0, 0).formulas = [[formula]];
                                espera context.sync();
                            } Atrapa (_) {
                                const fórmulasCol = []; para (Vuelo I = 0; i < body.rowCount; i++) {
                                    const fila = body.rowIndex + 1 + i;
                                    formulasCol.push([transformarFormulaFila(formula, nombres, idxAbsolutos, fila)]);
                                }
                                body.formulas = formulasCol;
                                espera context.sync();
                            }
                        } si no, {
                            const fórmulasCol = []; para (Vuelo I = 0; i < body.rowCount; i++) {
                                const fila = body.rowIndex + 1 + i;
                                formulasCol.push([transformarFormulaFila(formula, nombres, idxAbsolutos, fila)]);
                            }
                            body.formulas = formulasCol;
                            espera context.sync();
 }
 }
 
Feedback(`✅ Columna '${nombre}' añadida a la tabla '${STATE.tableName}'.`, Cierto);
                } si no, {
                    // RANGOS
                    const usado = hoja.getUsedRange();
                    usado.load("columnCount, rowCount, rowIndex, columnIndex");
                    espera context.sync();
    
                    const rowHeader = used.rowIndex; const filaDatos = usado.rowIndex + 1;
    
                    Vuelo colIdx = posicion === "final"
                        ? usado.columnIndex + usado.columnCount
                        : usado.columnIndex + ParseInt(posicion, 10) + 1;
    
                    si (posicion !== "final") {
                        hoja.getRangeByIndexes(0, colIdx, 1, 1).getEntireColumn().insert(Excel.InsertShiftDirection.right);
                        espera context.sync();
                    }
    
                    const cellCab = sheet.getCell(rowHeader, colIdx);
 cellCab.values = [[number]];
 cellCab.format.font.bold = Cierto;
    
                    const numFilasDatos = Matemáticas.max(1, usado.rowCount - 1);
                    const rangoDatos = hoja.getRangeByIndexes(filaDatos, colIdx, numFilasDatos, 1);
                    rangoDatos.formulas = [[formula]];
                    espera context.sync();
 
Feedback(`✅ Columna '${nombre}' insertada en el rango.`, Cierto);
                }
    
                documento.getElementById("col-nombre").value = "";
                documento.getElementById("col-formula").value = "";
                espera analizarLibro();
            });
        } Atrapa (e) {
            consola.error("ERROR anadirColumna:", e);
 Feedback("❌ Error al añadir columna: " + (e.message || JSON.stringify(e)), falso);
        }
    },

    // 3. MOSTRAR SELECTOR DE DUPLICADOS
    mostrarSelectorDupes: () => {
        const seleccionar = documento.getElementById("select-columna");
        select.innerHTML = "";

STATE.headers.forEach((H, yo) => {
            const OP = documento.createElement("opción");
 valor opt.= h;
 opt.innerText = h;
 select.appendChild(opt);
 }); documento.getElementById("bloque-dupes").style.display = "bloquear";
 Feedback("Selecciona la columna y pulsa 'Validar ahora'.", Cierto);
    },

    // 4. EJECUTAR VALIDACIÓN DE DUPLICADOS
    ejecutarDuplicados: asíncrono () => {
        const seleccionar = documento.getElementById("select-columna");
        const nombreColumna = select.value;

        Prueba {
            espera Excel.run(asíncrono (contexto) => { const hoja = context.workbook.worksheets.getActiveWorksheet();
                Vuelo rangoCol;

                si (STATE.type === "tabla") {
                    const table = sheet.tables.getItem(STATE.tableName);
 rangeCol = table.columns.getItem(columnname).getDataBodyRange();
 } si no, {
                    const usado = hoja.getUsedRange();
                    usado.load("rowCount, columnCount, columnIndex, values");
                    espera context.sync();

                    const encabezados = usado.values[0].map(h => String(h).trim());
                    const idxRelativo = encabezados.findIndex(h => h === nombreColumna);

                    si (idxRelativo === -1) {
 Feedback(`No se encontró la columna '${nombreColumna}'.`, falso);
                        Regreso;
                    }

                    const idxAbsoluto = usado.columnIndex + idxRelativo;
                    rangoCol = hoja.getRangeByIndexes(1, idxAbsoluto, usado.rowCount - 1, 1);
 }

rangoCol.load("valores");
                espera context.sync();

                const valores = rangoCol.values.flat();
                const visto = nuevo Set();
                const duplicados = nuevo Set();

valores.forEach(v => {
                    const valStr = String(v).trim();
                    si (valStr !== "" && valStr !== "nulo" && valStr !== "indefinido") {
                        si (vistos.has(valStr)) duplicados.add(valStr);
                        si no, vistos.add(valStr);
                    }
                });

                si (duplicates.size === 0) {
 Feedback(`No hay duplicados en '${nombreColumna}'.`, Cierto);
                    Regreso;
                }

                para (Vuelo I = 0; I < valores.length; i++) { const valStr = String(valores[i]).trim();
                    si (duplicados.has(valStr)) {
                        rangoCol.getCell(i, 0).format.fill.color = "#FFC7CE";
                    }
                }

                espera context.sync();
 Feedback(`${duplicados.size} valores duplicados resaltados en '${nombreColumna}'.`, Cierto);
            });
        } Atrapa (e) {
 Feedback("Error: " + e.message, falso);
        }
    },

    // 5. QUITAR RESALTADO
    quitarResaltado: asíncrono () => {
        const seleccionar = documento.getElementById("select-columna");
        const nombreColumna = select.value;

        Prueba {
            espera Excel.run(asíncrono (contexto) => { const hoja = context.workbook.worksheets.getActiveWorksheet();
                Vuelo rangoCol;

                si (STATE.type === "tabla") {
                    const table = sheet.tables.getItem(STATE.tableName);
 rangeCol = table.columns.getItem(columnname).getDataBodyRange();
 } si no, {
                    const usado = hoja.getUsedRange();
                    usado.load("rowCount, columnCount, columnIndex, values");
                    espera context.sync();

                    const encabezados = usado.values[0].map(h => String(h).trim());
                    const idxRelativo = encabezados.findIndex(h => h === nombreColumna);
                    const idxAbsoluto = usado.columnIndex + idxRelativo;
                    rangoCol = hoja.getRangeByIndexes(1, idxAbsoluto, usado.rowCount - 1, 1);
 }

rangeCol.format.fill.clear(); espera context.sync();

Feedback(`Resaltado quitado de '${nombreColumna}'.`, Cierto);
            });
        } Atrapa (e) {
 Feedback("Error: " + e.message, falso);
        }
    },

    // 6. FORMATO CONDICIONAL
    formatoCondicional: asíncrono () => {
        Prueba {
            espera Excel.run(asíncrono (contexto) => { const hoja = context.workbook.worksheets.getActiveWorksheet();
                Vuelo aplicadas = 0;

                const esMayormenteNumerica = (valores2D) => {
                    const valores = valores2D.flat().filter(v => v !== "" && v !== null && v !== indefinido);
                    si (valores.length === 0) Regreso falso;
                    const num = values.filter(v => tipo de v === "número" || (!isNaN(Número(v)) && isFinite(Número(v))));
                    Regreso num.length > valores.length * 0.5;
                };

                const aplicarDataBar = asíncrono (rango) => {
                    const cf = rango.conditionalFormats.add(Excel.ConditionalFormatType.dataBar);
                    cf.dataBar.positiveFormat.fillColor = "#0078d4";
                    cf.dataBar.negativeFormat.fillColor = "#d13438";
                    cf.dataBar.showDataBarOnly = falso;
                    espera context.sync();
                };

                si (STATE.type === "tabla") {
                    const tabla = hoja.tables.getItem(STATE.tableName);
                    tabla.rows.load("count");
                    tabla.columns.load("items");
                    espera context.sync();

                    si (tabla.rows.count === 0) { feedback("Tabla vacía.", falso); Regreso; }

                    para (Vuelo I = 0; I < tabla.columns.items.length; i++) { const dataBody = tabla.columns.items[i].getDataBodyRange();
                        dataBody.load("valores");
                        espera context.sync();

                        si (esMayormenteNumerica(dataBody.values)) {
                            Prueba {
                                espera aplicarDataBar(dataBody);
                                aplicadas++;
                            } Atrapa (e) {
                                consola.warn('No se pudo aplicar DataBar en la columna ${i}:', e.message);
                            }
                        }
                    }
                } si no, {
                    const numFilas = Matemáticas.max(0, STATE.nextRow - 1);
                    si (numFilas === 0) { feedback("Sin filas de datos.", falso); Regreso; }

                    para (Vuelo I = 0; i < STATE.headers.length; i++) {
                        const col = hoja.getRangeByIndexes(1, STATE.start Col + i, numFilas, 1);
                        col.load("valores");
                        espera context.sync();

                        si (esMajorormenteNumerica(col.values)) { Prueba {
                                espera aplicarDataBar(col);
                                aplicadas++;
                            } Atrapa (e) {
                                consola.warn('No se pudo aplicar DataBar en la columna ${i}:', e.message);
                            }
                        }
                    }
                }

                si (aplicadas > 0) {
 Feedback(`Barras de datos aplicadas a ${aplicadas} columna(s).`, Cierto);
                } si no, {
 Feedback("No se detectaron columnas numéricas o no se pudo aplicar el formato.", falso);
                }
            });
        } Atrapa (e) {
 Feedback("Error: " + e.message, falso);
        }
    },

    // 7. EXPORTAR CSV
    exportarCSV: asíncrono () => {
        Prueba {
            espera Excel.run(asíncrono (contexto) => { const hoja = context.workbook.worksheets.getActiveWorksheet();
                Vuelo datos;

                si (STATE.type === "tabla") {
                    const table = sheet.tables.getItem(STATE.tableName); const rango = tabla.getRange();
                    rango.load("valores");
                    espera context.sync();
                    datos = rango.values;
                } si no, {
                    const usado = hoja.getUsedRange();
                    usado.load("valores");
                    espera context.sync();
                    datos = usado.values;
                }

                const csv = datos.map(fila => row.map(celda => `"${String(cell).replace(/"/g, '""')}"`).join(";")).join("\n");
                const blob = nuevo Blob(["\ufeff" + csv], { tipo: "text/csv; charset=utf-8;" });
                const url = URL.createObjectURL(blob);
                const Enlace = documento.createElement("a");
                link.href = url;
                link.download = 'export_${STATE.tableName || "datos"}_${Date.now()}.csv';
 link.click();
 Feedback("CSV descargado.", Cierto);
            });
        } Atrapa (e) {
 Feedback("Error: " + e.message, falso);
        }
    },

    // 8. RESALTAR STOCK BAJO
    resaltarStockBajo: asíncrono () => {
        Prueba {
            espera Excel.run(asíncrono (contexto) => { const hoja = context.workbook.worksheets.getActiveWorksheet();
                const idxStock = STATE.headers.findIndex(h => h.toLowerCase().includes("stock"));
                si (idxStock === -1) {
 Feedback("No se encontró columna 'Stock'.", falso);
                    Regreso;
                }

                Vuelo rangoCol;
                si (STATE.type === "tabla") {
                    const tabla = hoja.tables.getItem(STATE.tableName);
                    rangoCol = tabla.columns.getItemAt(idxStock).getDataBodyRange();
                } si no, {
                    const absoluteColIdx = STATE.startCol + idxStock;
                    rangoCol = hoja.getRangeByIndexes(1, absoluteColIdx, STATE.nextRow - 1, 1);
 }

rangoCol.conditionalFormats.add(Excel.ConditionalFormatType.cellValue); espera context.sync();
 Feedback("Stock bajo (<10) resaltado.", Cierto);
            });
        } Atrapa (e) {
 Feedback("Error: " + e.message, falso);
        }
    },

    // 9. LIMPIAR FORMATO
    clearFormat: asíncrono () => {
        Prueba {
            espera Excel.run(asíncrono (contexto) => { const rango = context.workbook.getSelectedRange();
                rango.format.clear();
                espera context.sync();
 Feedback("Formato limpiado.", Cierto);
            });
        } Atrapa (e) {
 Feedback("Error: " + e.message, falso);
        }
    },

    // 10. LISTAR HOJAS
    listarHojas: asíncrono () => {
        Prueba {
            espera Excel.run(asíncrono (contexto) => { const hojas = context.workbook.worksheets;
                hojas.load("elementos/nombre");
                espera context.sync();
                const nombres = hojas.items.map(h => h.name).join(", ");
 Feedback("Hojas: " + nombres, Cierto);
            });
        } Atrapa (e) {
 Feedback("Error: " + e.message, falso);
        }
    }
};

// ====== UTILIDAD ======
Retroalimentación de función (MSG, OK) {
    const s = documento.getElementById("estado");
    s.innerText = (ok ? "✅ " : "❌ ") + MSG;
 s.style.color = ¿vale? "#107c10" : "#a80000";
    setTimeout(() => { s.innerText = ""; }, 5000);
}
