// ====== CONFIGURACIÓN DE HERRAMIENTAS (añade líneas aquí) ======
// when(perfil, columnas) decide si el botón aparece en ese modo.
const HERRAMIENTAS = [
  { id:"fecha",    label:"📅 Insertar fecha de hoy", perfil:["factura"],        handler: insertarFecha },
  { id:"moneda",   label:"💰 Formatear como moneda", perfil:["factura"],        handler: formatoMoneda },
  { id:"iva",      label:"🧮 Añadir columna IVA",    perfil:["factura"],        handler: anadirIVA },
  { id:"resaltar", label:"🎨 Resaltar celda activa", perfil:["inventario"],     handler: resaltarCelda },
  { id:"limpiar",  label:"🧹 Limpiar formato",       perfil:["inventario","generico"], handler: limpiarFormato },
  { id:"hola",     label:"✏️ Escribir 'Hola'",       perfil:["generico"],       handler: escribirHola },
  { id:"hojas",    label:"📑 Listar hojas",          perfil:["generico","factura","inventario"], handler: mostrarHojas },
];

// ====== INICIALIZACIÓN OBLIGATORIA ======
Office.onReady((info) => {
  if (info.host === Office.HostType.Excel) analizarLibro();
});

async function analizarLibro() {
  try {
    await Excel.run(async (context) => {
      const wb = context.workbook;
      wb.load("name");
      const hojas = wb.worksheets; hojas.load("items/name,items/visibility");
      const rangos = wb.names; rangos.load("items/name");
      const tablas = wb.tables; tablas.load("items/name");
      const hojaActiva = wb.worksheets.getActiveWorksheet(); hojaActiva.load("name");
      const cfgRango = wb.names.getItemOrNullObject("PANEL_CONFIG"); cfgRango.load("isNullObject");
      const hojaConfig = wb.worksheets.getItemOrNullObject("_config"); hojaConfig.load("isNullObject");
      await context.sync();

      // 1) Hoja oculta _config (prioridad máxima)
      let perfil = "";
      let fuente = "";
      if (!hojaConfig.isNullObject) {
        const usado = hojaConfig.getUsedRange(); usado.load("values");
        await context.sync();
        const mapa = {};
        usado.values.forEach(r => { if (r[0]) mapa[String(r[0]).trim().toLowerCase()] = String(r[1]||"").trim().toLowerCase(); });
        if (mapa["perfil"]) { perfil = mapa["perfil"]; fuente = "hoja _config"; }
      }
      // 2) Rango PANEL_CONFIG
      if (!perfil && !cfgRango.isNullObject) {
        const r = cfgRango.getRange(); r.load("values"); await context.sync();
        perfil = String(r.values[0][0]).trim().toLowerCase(); fuente = "rango PANEL_CONFIG";
      }

      // 3) Detección por columnas de encabezado de la hoja activa
      let columnas = [];
      if (!perfil) {
        const fila1 = hojaActiva.getUsedRange().getRow(0); fila1.load("values");
        await context.sync();
        columnas = (fila1.values[0] || []).map(c => String(c).trim().toLowerCase());
        const tiene = (...claves) => columnas.some(c => claves.includes(c));
        if (tiene("importe","iva","cliente","base imponible","total")) { perfil = "factura"; fuente = "columnas de encabezado"; }
        else if (tiene("referencia","cantidad","stock","sku","ubicación","ubicacion")) { perfil = "inventario"; fuente = "columnas de encabezado"; }
      }

      // 4) Fallback por nombre de libro/hoja/tabla
      if (!perfil) {
        const nl = wb.name.toLowerCase(), nh = hojaActiva.name.toLowerCase();
        const tn = tablas.items.map(t => t.name.toLowerCase());
        if (nl.includes("factura") || nl.includes("invoice") || tn.some(t=>t.includes("factura"))) { perfil="factura"; fuente="nombre libro/tabla"; }
        else if (nl.includes("inventario") || nh.includes("inventario") || tn.some(t=>t.includes("stock"))) { perfil="inventario"; fuente="nombre libro/hoja/tabla"; }
        else { perfil="generico"; fuente="modo por defecto"; }
      }

      // Diagnóstico
      const ul = document.getElementById("lista-diagnostico"); ul.innerHTML = "";
      const add = (t, m=false) => { const li=document.createElement("li"); if(m) li.className="modo"; li.innerText=t; ul.appendChild(li); };
      add("📕 Libro: " + wb.name);
      add("📗 Hoja activa: " + hojaActiva.name);
      add("🔎 Perfil: " + perfil.toUpperCase(), true);
      add("⚙️ Fuente: " + fuente);
      if (columnas.length) add("🧾 Columnas: " + columnas.filter(Boolean).slice(0,8).join(", "));

      renderBotones(perfil);
    });
  } catch (e) { console.error(e); }
}

// ====== RENDER DINÁMICO DE BOTONES ======
function renderBotones(perfil) {
  const cont = document.getElementById("botones-dinamicos"); cont.innerHTML = "";
  const vis = HERRAMIENTAS.filter(h => h.perfil.includes(perfil));
  document.getElementById("titulo-seccion").innerText =
    perfil === "factura" ? "Herramientas de Facturación" :
    perfil === "inventario" ? "Herramientas de Inventario" : "Herramientas Generales";
  vis.forEach(h => {
    const btn = document.createElement("button");
    btn.className = "btn-primary";
    btn.innerText = h.label;
    btn.onclick = () => h.handler();
    cont.appendChild(btn);
  });
  if (!vis.length) cont.innerHTML = "<p class='status-text'>Sin herramientas para este perfil.</p>";
}

// ====== ACCIONES ======
async function insertarFecha(){ await ejecutar(async c=>{const r=c.workbook.getSelectedRange();r.values=[[new Date().toLocaleDateString()]];r.format.font.bold=true;},"Fecha insertada."); }
async function formatoMoneda(){ await ejecutar(async c=>{const r=c.workbook.getSelectedRange();r.numberFormat=[["$#,##0.00"]];},"Formato moneda."); }
async function resaltarCelda(){ await ejecutar(async c=>{const r=c.workbook.getSelectedRange();r.format.fill.color="#FFF2CC";},"Celda resaltada."); }
async function limpiarFormato(){ await ejecutar(async c=>{const r=c.workbook.getSelectedRange();r.clear(Excel.ClearApplyTo.formats);},"Formato limpiado."); }
async function escribirHola(){ await ejecutar(async c=>{const r=c.workbook.getSelectedRange();r.values=[["Hola desde el Panel"]];},"Texto insertado."); }
async function anadirIVA() {
  try {
    await Excel.run(async (context) => {
      const hoja = context.workbook.worksheets.getActiveWorksheet();
      const tablas = hoja.tables; tablas.load("items");
      await context.sync();

      if (tablas.items.length > 0) {
        // Hay tabla: se añade columna real al final
        const tabla = tablas.items[0];
        const nueva = tabla.columns.add("IVA", false); // false = sin datos iniciales
        await context.sync();
        // Rellenar la columna con fórmula (21% sobre "Importe" si existe)
        const datos = tabla.getDataBodyRange(); datos.load("rowCount,values");
        await context.sync();
        const encabezados = tabla.getHeaderRowRange().values[0].map(h => String(h).toLowerCase());
        const idxImporte = encabezados.findIndex(h => h.includes("importe") || h.includes("base"));
        if (idxImporte >= 0) {
          const colLetra = tabla.getHeaderRowRange().getCell(0, idxImporte).address.split("!")[1].replace(/\d+/g,"");
          nueva.getDataBodyRange().formulas = Array.from({length: datos.rowCount}, (_,i) => [ "="+colLetra+(i+2)+"*0.21" ]);
        }
        await context.sync();
        feedback("Columna IVA añadida a la tabla.", true);
      } else {
        // Sin tabla: escribir "IVA" en la primera columna vacía de la fila 1
        const usado = hoja.getUsedRange(); usado.load("columnCount,rowCount");
        await context.sync();
        const encabezado = hoja.getCell(0, usado.columnCount);
        encabezado.values = [["IVA"]];
        encabezado.format.font.bold = true;
        await context.sync();
        feedback("Encabezado IVA añadido a la derecha del rango.", true);
      }
    });
  } catch (e) { feedback("Error: " + e.message, false); }
}
async function mostrarHojas(){
  await Excel.run(async c=>{ const ws=c.workbook.worksheets; ws.load("items/name"); await c.sync();
    document.getElementById("estado").innerText="📑 Hojas: "+ws.items.map(h=>h.name).join(", "); });
}
async function ejecutar(accion,msg){
  try{ await Excel.run(async c=>{ accion(c); await c.sync(); });
    const s=document.getElementById("estado"); s.innerText="✅ "+msg; s.style.color="#107c10";
  }catch(e){ const s=document.getElementById("estado"); s.innerText="❌ "+e.message; s.style.color="#a80000"; }
}
