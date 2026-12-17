// Inicialización obligatoria para complementos independientes
Office.onReady((info) => {
    if (info.host === Office.HostType.Excel) {
        analizarLibro();
    }
});

async function analizarLibro() {
    try {
        await Excel.run(async (context) => {
            const wb = context.workbook;
            wb.load("name");
            const hojas = wb.worksheets; hojas.load("items/name");
            const rangosNombrados = wb.names; rangosNombrados.load("items/name");
            const tablas = wb.tables; tablas.load("items/name");
            const hojaActiva = wb.worksheets.getActiveWorksheet(); hojaActiva.load("name");
            const cfg = wb.names.getItemOrNullObject("PANEL_CONFIG");
            cfg.load("isNullObject");
            await context.sync();

            let modoConfig = "";
            if (!cfg.isNullObject) {
                const r = cfg.getRange(); r.load("values");
                await context.sync();
                modoConfig = String(r.values[0][0]).trim().toLowerCase();
            }

            const nombresHojas = hojas.items.map(h => h.name);
            const nombresTablas = tablas.items.map(t => t.name);
            const nombresRangos = rangosNombrados.items.map(n => n.name);
            const nombreLibro = wb.name.toLowerCase();
            const nombreHoja = hojaActiva.name.toLowerCase();

            const ul = document.getElementById("lista-diagnostico");
            ul.innerHTML = "";
            const add = (txt, esModo = false) => {
                const li = document.createElement("li");
                if (esModo) li.className = "modo";
                li.innerText = txt; ul.appendChild(li);
            };
            add("📕 Libro: " + wb.name);
            add("📗 Hoja activa: " + hojaActiva.name);
            add("🔗 Rangos: " + (nombresRangos.length ? nombresRangos.join(", ") : "ninguno"));
            add("📊 Tablas: " + (nombresTablas.length ? nombresTablas.join(", ") : "ninguna"));

            let modo = "";
            if (modoConfig === "factura" || modoConfig === "inventario" || modoConfig === "generico") {
                modo = modoConfig; add("⚙️ Fuente: rango PANEL_CONFIG", true);
            } else if (nombreLibro.includes("factura") || nombresTablas.some(t => t.toLowerCase().includes("factura"))) {
                modo = "factura"; add("⚙️ Fuente: nombre libro/tabla", true);
            } else if (nombreLibro.includes("inventario") || nombreHoja.includes("inventario") || nombresTablas.some(t => t.toLowerCase().includes("stock"))) {
                modo = "inventario"; add("⚙️ Fuente: nombre libro/hoja/tabla", true);
            } else {
                modo = "generico"; add("⚙️ Fuente: modo por defecto", true);
            }
            mostrarModo(modo);
        });
    } catch (error) { console.error(error); }
}

function mostrarModo(modo) {
    document.getElementById("acciones-factura").style.display = "none";
    document.getElementById("acciones-inventario").style.display = "none";
    document.getElementById("acciones-genericas").style.display = "none";
    if (modo === "factura") document.getElementById("acciones-factura").style.display = "block";
    else if (modo === "inventario") document.getElementById("acciones-inventario").style.display = "block";
    else document.getElementById("acciones-genericas").style.display = "block";
}

// Funciones de acción
async function insertarFecha() { await ejecutar(async c => { const r = c.workbook.getSelectedRange(); r.values = [[new Date().toLocaleDateString()]]; r.format.font.bold = true; }, "Fecha insertada."); }
async function formatoMoneda() { await ejecutar(async c => { const r = c.workbook.getSelectedRange(); r.numberFormat = [["$#,##0.00"]]; }, "Formato moneda aplicado."); }
async function resaltarCelda() { await ejecutar(async c => { const r = c.workbook.getSelectedRange(); r.format.fill.color = "#FFF2CC"; }, "Celda resaltada."); }
async function limpiarFormato() { await ejecutar(async c => { const r = c.workbook.getSelectedRange(); r.clear(Excel.ClearApplyTo.formats); }, "Formato limpiado."); }
async function escribirHola() { await ejecutar(async c => { const r = c.workbook.getSelectedRange(); r.values = [["Hola desde el Panel"]]; }, "Texto insertado."); }
async function mostrarHojas() {
    await Excel.run(async c => {
        const ws = c.workbook.worksheets; ws.load("items/name"); await c.sync();
        document.getElementById("estado").innerText = "📑 Hojas: " + ws.items.map(h => h.name).join(", ");
    });
}

async function ejecutar(accion, msg) {
    try {
        await Excel.run(async c => { accion(c); await c.sync(); });
        const s = document.getElementById("estado"); s.innerText = "✅ " + msg; s.style.color = "#107c10";
    } catch (error) {
        const s = document.getElementById("estado"); s.innerText = "❌ " + error.message; s.style.color = "#a80000";
    }
}