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

                    Calcular nextRow
                    Prueba {
                        tablaRef.rows.load("count");
                        espera context.sync();
                        STATE.nextRow = tablaRef.rows.count + 1;
                        consola.log("📏 Filas de datos:", tablaRef.rows.count);
                    } Atrapa (e) {
                        STATE.nextRow = 1;
                        consola.warn("⚠️ No se pudo calcular nextRow:", e.message);
                    }
                }
            } Atrapa (e) {
                consola.warn("Error al cargar tablas:", e.message);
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

    // 2. AÑADIR COLUMNA PERSONALIZADA (CORREGIDO PARA TABLAS + RANGOS)
    anadirColumna: asíncrono () => {
        const número = documento.getElementById("col-nombre").valor.trim(); const formulaRaw = documento.getElementById("col-formula").valor.trim(); const posicion = documento.getElementById("col-posicion").valor; si (!número) { feedback("Introduce un nombre para la columna.", falso); Regreso; }
        si (!formulaRaw) { feedback("Introduce una fórmula.", falso); Regreso; }
        si (!formulaRaw.startsWith("=")) { feedback("La fórmula debe comenzar con '='", falso); Regreso; }
        const formula = formulaRaw;

        // PASO 1: Crear columna en un run COMPLETAMENTE AISLADO (con posición real en tablas)
        Prueba {
            espera Excel.run(asíncrono (contexto) => { const hoja = context.workbook.worksheets.getActiveWorksheet();
                si (STATE.type === "tabla") {
                    const table = sheet.tables.getItem(STATE.tableName); const cols = tabla.columns;
                    cols.load("elementos/nombre, conteo");
                    espera context.sync();

                    si (cols.items.some(c => c.name.toLowerCase() === nombre.toLowerCase())) {
                        lanzar Objetivo.assign(nuevo Error(`La columna '${nombre}' ya existe.`), { código: "ItemReadyExists" });
                    }

                    Vuelo indexInsert = indefinido;
                    si (posicion !== "final") {
                        const idxBase = ParseInt(posicion, 10);
                        si (!Número.isNaN(idxBase)) {
                            indexInsert = Matemáticas.min(idxBase + 1, columnas.ítems.longitud);
 }
 }

tabla.columns.add(indexInsert, indefinido, número); espera context.sync();
                    consola.log("✅ Columna creada:", número);
 }
 });
 } Atrapa (e) {
            si (e.message.includes("ya existe") || e.code === "ItemReadyExists") {
 Feedback(`La columna '${nombre}' ya existe.`, falso);
                Regreso;
 }
 Feedback(" ❌ Error al crear columna: " + e.message, falso);
            Regreso;
        }

        // PASO 2: Insertar fórmula en otro run separado
        Prueba {
            espera Excel.run(asíncrono (contexto) => { const hoja = context.workbook.worksheets.getActiveWorksheet();

                si (STATE.type === "tabla") {
                    const table = sheet.tables.getItem(STATE.tableName); // Leer header
                    const header = tabla.getHeaderRowRange();
                    header.load("values, columnIndex");
                    espera context.sync();
                    const números = encabezado.valores[0].map(h => String(h).trim());
                    const idxAbsolutos = nombres.map((_, yo) => header.columnIndex + i);

                    // Obtener la columna recién creada
                    const col = table.columns.getItem(nombre); const body = col.getDataBodyRange();
                    body.load("rowCount, rowIndex");
                    espera context.sync();
                    consola.log(" 📏 Body rowCount:", cuerpo.rowCount); si (body.rowCount > 0) {
                        const usaEstructurada = /\[@[^\]]+\]/.test(fórmula); si (usaEstructurada) {
                            Prueba {
                                body.getCell(0, 0).formulas = [[formula]];
                                espera context.sync();
                            } Atrapa (_) {
                                const filaInicio = body.rowIndex + 1;
                                const fórmulasCol = []; para (Vuelo I = 0; i < body.rowCount; i++) {
                                    const f = transformarFormulaFila(formula, nombres, idxAbsolutos, filaInicio + i);
                                    formulasCol.push([f]);
                                }
                                body.formulas = formulasCol;
                                espera context.sync();
                            }
                        } si no, {
                            const filaInicio = body.rowIndex + 1;
                            const fórmulasCol = []; para (Vuelo I = 0; i < body.rowCount; i++) {
                                const f = transformarFormulaFila(formula, nombres, idxAbsolutos, filaInicio + i);
                                formulasCol.push([f]);
                            }
                            body.formulas = formulasCol;
                            espera context.sync();
                        }
                        consola.log("✅ Fórmulas insertadas");
 Feedback(`✅ Columna '${nombre}' creada con fórmula en ${body.rowCount} fila(s).`, Cierto);
                    } si no, {
 Feedback(`⚠️ Columna '${nombre}' creada. Tabla sin filas de datos.`, Cierto);
                    }
                } si no, {
                    // RANGOS (intacto)
                    const usado = hoja.getUsedRange();
                    usado.load("columnCount, rowCount, rowIndex, columnIndex");
                    espera context.sync();

                    const filaDatos = usado.rowIndex + 1;

                    Vuelo colIdx;
                    si (posicion === "final") {
                        colIdx = usado.columnIndex + usado.columnCount;
                    } si no, {
                        colIdx = usado.columnIndex + ParseInt(posicion) + 1;
                        const colARellenar = hoja.getRangeByIndexes(0, colIdx, 1, 1).getEntireColumn();
                        colARellenar.insert(Excel.InsertShiftDirection.right);
                        espera context.sync();
 }

hoja.getCell(usado.rowIndex, colIdx).values = [[nombre]];
 hoja.getCell(usado.rowIndex, colIdx).format.font.bold = Cierto;
                    espera context.sync();

hoja.getCell(filaDatos, colIdx).formulas = [[formula]]; espera context.sync();
                    consola.log("✅ Fórmula insertada en fila", filaDatos + 1);

Feedback(`✅ Columna '${nombre}' insertada. Fórmula en fila ${filaDatos + 1}. Cópiala hacia abajo.`, Cierto);
                }

                documento.getElementById("col-nombre").value = "";
                documento.getElementById("col-formula").value = "";
                espera analizarLibro();
            });
        } Atrapa (e) {
 Feedback(" ❌ Error: " + (e.message || JSON.stringify(e)), falso);
            consola.error("ERROR COMPLETO:", e);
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

    // 6. FORMATO CONDICIONAL (CORREGIDO PARA TABLAS Y DATA BAR)
    formatoCondicional: asíncrono () => {
        Prueba {
            espera Excel.run(asíncrono (contexto) => { const hoja = context.workbook.worksheets.getActiveWorksheet();
                Vuelo aplicadas = 0;

                const aplicarDataBar = asíncrono (rango) => {
                    Prueba {
                        const cf = rango.format.conditionalFormats.add(Excel.ConditionalFormatType.dataBar);
                        cf.dataBar.positiveFormat.fillColor = "#0078d4";
                        cf.dataBar.negativeFormat.fillColor = "#d13438";
                        cf.dataBar.showDataBarOnly = falso;
                        espera context.sync();
                        Regreso Cierto;
                    } Atrapa (e) {
                        consola.warn("No se pudo aplicar DataBar:", e.message);
                        Regreso falso;
                    }
                };

                si (STATE.type === "tabla") {
                    const tabla = hoja.tables.getItem(STATE.tableName);
                    tabla.rows.load("count");
                    tabla.columns.load("items");
                    espera context.sync();
                    si (tabla.rows.count === 0) { feedback("Tabla vacía.", falso); Regreso; }

                    // Iterar sobre columnas
                    para (Vuelo I = 0; I < tabla.columns.items.length; i++) { const col = tabla.columns.items[i];
                        const dataBody = col.getDataBodyRange();
                        dataBody.load("valores");
                        espera context.sync();

                        const valores = dataBody.values.flat().filter(v => v !== "" && v !== null);
                        const numericos = valores.filter(v => tipo de v === 'número' || (!isNaN(parseFloat(v)) && isFinite(v)));

                        si (numéricos.longitud > valores.longitud * 0.5) {
                            si (espera aplicarDataBar(dataBody)) aplicadas++;
                        }
                    }
                } si no, {
                    para (Vuelo I = 0; i < STATE.headers.length; i++) {
                        const absoluteColIdx = STATE.startCol + i;
                        const col = hoja.getRangeByIndexes(1, absoluteColIdx, STATE.nextRow - 1, 1);
                        col.load("valores");
                        espera context.sync();

                        const valores = col.values.flat().filter(v => v !== "" && v !== null);
                        const numericos = valores.filter(v => tipo de v === 'número' || (!isNaN(parseFloat(v)) && isFinite(v)));
                        si (numéricos.longitud > valores.longitud * 0.5) {
                            si (espera aplicarDataBar(col)) aplicadas++;
                        }
                    }
                }

                si (aplicadas > 0) {
 Feedback(`Barras de datos aplicadas a ${aplicadas} columna(s).`, Cierto);
                } si no, {
 Feedback("No se detectaron columnas numéricas.", falso);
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

rangoCol.format.conditionalFormats.addExcelCellIsRule(
 Excel.ConditionalFormatOperator.lessThan,
 ["10"],
                    null,
                    { color: "#FF0000" }
                );
                espera context.sync();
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
