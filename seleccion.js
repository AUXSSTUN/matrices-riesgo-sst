/* =========================================================
   BUSCADOR DE MATRICES IPEVR · Módulo de Selección
   - Acceso de Selección con clave propia (la valida Supabase).
   - Constancia de socialización con la matriz completa (PDF).
   - En modo edición: SST sube el Excel de cada matriz.
   Requiere que index.html exponga window.APP.
   ========================================================= */
(function () {
  "use strict";
  const APP = window.APP;
  if (!APP) { console.warn("seleccion.js: window.APP no está disponible"); return; }

  const $ = s => document.querySelector(s);
  const esc = APP.esc;
  const LLAVE = "seleccion-clave";
  const XLSX_URL = "https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js";

  let clave = null;                 // clave vigente en esta pestaña (Selección o primer ingreso)
  let rol = null;                   // "seleccion" | "primer"
  let contenidos = null;            // resumen de Excel cargados (modo edición): { matriz_id: {...} }
  const leer = () => { try { return JSON.parse(sessionStorage.getItem(LLAVE) || "null"); } catch (e) { return null; } };
  const guardar = v => { try { v ? sessionStorage.setItem(LLAVE, JSON.stringify(v)) : sessionStorage.removeItem(LLAVE); } catch (e) {} };
  const esSel = () => rol === "seleccion";

  /* ---------------- Estilos ---------------- */
  const css = document.createElement("style");
  css.textContent = `
  body.seleccionando .barra{background:linear-gradient(104deg,#1f4f86 0%,#2b6cb0 50%,#3f86cf 100%)}
  .cinta-sel{display:none;background:#e8f0fb;border-bottom:1px solid #bcd3f0;color:#1f4f86;font-size:.85rem;font-weight:600}
  :root[data-tema="oscuro"] .cinta-sel{background:#17283d;border-color:#24466e;color:#9cc3f0}
  body.seleccionando .cinta-sel,body.editando .cinta-sel.con-clave{display:block}
  body.primer .barra{background:linear-gradient(104deg,#13603c 0%,#1b7f4b 50%,#2f9e63 100%)}
  body.primer .cinta-sel{background:#e6f4ec;border-color:#b9dfc8;color:#13603c}
  :root[data-tema="oscuro"] body.primer .cinta-sel{background:#12281c;border-color:#1f4a33;color:#8fd6ac}
  .btn-verde{background:#1b7f4b;color:#fff}
  .clave-mes{font-family:"IBM Plex Mono",ui-monospace,monospace;font-size:.95rem;background:rgba(255,255,255,.75);border:1px dashed currentColor;border-radius:8px;padding:3px 9px;margin:0 4px;letter-spacing:.06em}
  :root[data-tema="oscuro"] .clave-mes{background:rgba(0,0,0,.25)}
  .cinta-sel .caja{display:flex;gap:10px;align-items:center;flex-wrap:wrap;padding-top:9px;padding-bottom:9px}
  .cinta-sel .caja span{flex:1;min-width:220px}
  .btn-azul{background:#2b6cb0;color:#fff}
  .estado-excel{font-size:.72rem;font-weight:700;padding:4px 9px;border-radius:7px;display:inline-block}
  .estado-excel.ok{background:rgba(27,127,75,.12);color:var(--ok)}
  .estado-excel.no{background:rgba(203,51,59,.1);color:var(--vencida)}
  .resumen-excel{border:1px solid var(--linea);border-radius:12px;padding:12px 14px;background:var(--fondo);font-size:.9rem;margin-bottom:10px}
  .resumen-excel b{display:inline-block;min-width:130px}
  .aviso-amarillo{background:rgba(255,205,0,.16);border:1px solid rgba(181,127,0,.35);border-radius:10px;padding:9px 12px;font-size:.86rem;margin:8px 0}
  .lista-mat{margin:4px 0 12px;padding-left:18px;font-size:.9rem}
  .lista-mat li{margin:3px 0}
  .hist{width:100%;border-collapse:collapse;font-size:.82rem}
  .hist th,.hist td{border-bottom:1px solid var(--linea);padding:7px 6px;text-align:left;vertical-align:top}
  .hist th{font-size:.7rem;text-transform:uppercase;letter-spacing:.05em;color:var(--suave)}
  .caja-modal.ancha{max-width:900px}
  .tabla-scroll{max-height:55vh;overflow:auto;border:1px solid var(--linea);border-radius:10px}
  `;
  document.head.appendChild(css);

  /* ---------------- Utilidades de modal ---------------- */
  function modal(id, ancha){
    let t = document.getElementById(id);
    if (t) return t;
    t = document.createElement("div");
    t.className = "telon"; t.id = id;
    t.innerHTML = '<div class="caja-modal' + (ancha ? " ancha" : " angosta") + '"></div>';
    t.addEventListener("click", e => { if (e.target === t) APP.cerrar("#" + id); });
    document.body.appendChild(t);
    return t;
  }
  function llenar(id, html, ancha){
    const t = modal(id, ancha);
    const caja = t.querySelector(".caja-modal");
    caja.className = "caja-modal" + (ancha ? " ancha" : "");
    caja.innerHTML = html;
    caja.querySelectorAll("[data-cerrar]").forEach(b => b.onclick = () => APP.cerrar("#" + id));
    APP.abrir("#" + id);
    return caja;
  }
  function error(caja, msg){
    const e = caja.querySelector(".error");
    if (!e) return;
    e.textContent = msg; e.classList.add("ver");
    caja.classList.remove("temblar"); void caja.offsetWidth; caja.classList.add("temblar");
  }

  /* ---------------- Barra superior ---------------- */
  const barra = document.querySelector(".barra-der");
  const boton = (id, texto) => {
    const b = document.createElement("button");
    b.className = "btn btn-fantasma btn-xs"; b.id = id; b.textContent = texto;
    barra.insertBefore(b, document.getElementById("btnModo"));
    return b;
  };
  const btnPrimer = boton("btnPrimerIngreso", "Primer ingreso");
  const btnSel = boton("btnSeleccion", "Selección");
  const btnConst = boton("btnConstancias", "Constancias");
  btnConst.style.display = "none";

  const cinta = document.createElement("div");
  cinta.className = "cinta-sel";
  cinta.innerHTML = '<div class="caja"><span id="cintaTxt"></span><span id="cintaClave" style="flex:none;min-width:0"></span>' +
    '<button class="btn btn-xs btn-azul" id="btnHistSel">Constancias generadas</button></div>';
  document.querySelector(".barra").after(cinta);

  const nombreMes = m => { const [a, n] = String(m).split("-"); return new Date(+a, +n - 1, 1).toLocaleDateString("es-CO", { month: "long", year: "numeric" }); };
  async function mostrarClaveMes(){
    const span = $("#cintaClave");
    span.innerHTML = "";
    cinta.classList.remove("con-clave");
    const verla = esSel() || (APP.edicion && !clave);
    if (!verla || !APP.sb) return;
    try {
      const { data, error: e } = await APP.sb.rpc("clave_primer_ingreso", { p_clave: esSel() ? clave : null });
      if (e) throw e;
      const c = Array.isArray(data) ? data[0] : data;
      if (!c) return;
      span.innerHTML = 'Clave de primer ingreso de ' + esc(nombreMes(c.mes)) + ':<span class="clave-mes">' + esc(c.clave) + '</span>' +
        '<small style="font-weight:500">cambia el ' + esc(fechaLarga(c.vence_siguiente)) + '</small>';
      cinta.classList.add("con-clave");
    } catch (e) { console.warn("Clave de primer ingreso no disponible:", e.message || e); }
  }

  function pintarBarra(){
    btnSel.textContent = esSel() ? "Salir de Selección" : "Selección";
    btnPrimer.textContent = rol === "primer" ? "Salir de primer ingreso" : "Primer ingreso";
    btnSel.style.display = rol === "primer" ? "none" : "inline-block";
    btnPrimer.style.display = esSel() || APP.edicion ? "none" : "inline-block";
    document.body.classList.toggle("seleccionando", !!clave);
    document.body.classList.toggle("primer", rol === "primer");
    btnConst.style.display = (APP.edicion && !clave) ? "inline-block" : "none";
    $("#btnHistSel").style.display = esSel() ? "inline-block" : "none";
    $("#cintaTxt").textContent = rol === "primer"
      ? "Primer ingreso · Busque su sede, su departamento y su cargo, y presione «Generar mi constancia»."
      : esSel() ? "Modo Selección · Busque el cargo de la persona que ingresa y presione «Generar constancia»."
      : "Modo edición";
    mostrarClaveMes();
  }

  function salir(){ clave = null; rol = null; guardar(null); pintarBarra(); APP.pintarCargo(); }

  function pedirClave(tipo){
    if (clave) { salir(); return; }
    if (!APP.sb) { APP.aviso("La página está sin conexión. Intente más tarde."); return; }
    const sel = tipo === "seleccion";
    const caja = llenar("mAcceso", `
      <h2>${sel ? "Acceso Selección" : "Primer ingreso"}</h2>
      <p class="pie-txt">${sel ? "Escriba la clave de Selección para generar constancias de socialización de la matriz IPEVR."
        : "Si está ingresando a la Universidad, escriba la clave de primer ingreso que le entregó Selección. Con ella podrá generar la constancia de su matriz IPEVR."}</p>
      <div class="campo"><label for="claveAcc">${sel ? "Clave de Selección" : "Clave de primer ingreso"}</label><input type="${sel ? "password" : "text"}" id="claveAcc" autocomplete="off" ${sel ? "" : 'placeholder="XXXX-XXXX" style="text-transform:uppercase"'}></div>
      <p class="error"></p>
      <div class="pie"><button class="btn btn-plano" data-cerrar>Cancelar</button><button class="btn ${sel ? "btn-azul" : "btn-verde"}" id="entrarAcc">Entrar</button></div>`);
    const entrar = async () => {
      const v = $("#claveAcc").value.trim();
      if (!v) return error(caja, "Escriba la clave.");
      $("#entrarAcc").disabled = true;
      try {
        const { data, error: e } = await APP.sb.rpc("acceso_rol", { p_clave: v });
        if (e) throw e;
        if (data !== tipo) return error(caja, sel ? "La clave no es correcta." : "La clave no es correcta o ya venció. Pídale la clave vigente a Selección.");
        clave = v; rol = data; guardar({ clave, rol });
        APP.cerrar("#mAcceso");
        pintarBarra();
        APP.cambiarModo("cargo");
        APP.aviso(sel ? "Modo Selección activo" : "Bienvenido(a). Busque su cargo para generar su constancia");
      } catch (e) {
        console.error(e);
        error(caja, "No se pudo validar la clave. Intente de nuevo en un momento.");
      } finally { const b = $("#entrarAcc"); if (b) b.disabled = false; }
    };
    $("#entrarAcc").onclick = entrar;
    $("#claveAcc").addEventListener("keydown", e => { if (e.key === "Enter") entrar(); });
    setTimeout(() => $("#claveAcc").focus(), 60);
  }
  btnSel.onclick = () => pedirClave("seleccion");
  btnPrimer.onclick = () => pedirClave("primer");

  /* ---------------- Matrices de un cargo ---------------- */
  function matricesDelCargo(dep, cargo){
    const tips = cargo[1] || [], principales = cargo[2] || [], otras = cargo[3] || [];
    const unicos = new Map();
    const agregar = (lista, rol) => lista.forEach(d => { if (d && !unicos.has(d.id)) unicos.set(d.id, { d, rol }); });
    principales.forEach(n => agregar(APP.buscarMatriz(n), "principal"));
    if (!principales.length && tips[0]) {
      const categoria = APP.listaTipos().find(x => APP.clave(x) === APP.clave(tips[0]));
      if (!categoria) agregar(APP.matricesDeTipologia(tips[0], dep[0]).lista, "principal");
    }
    otras.forEach(n => agregar(APP.buscarMatriz(n), "interes"));
    const faltan = principales.concat(otras).filter(n => !APP.buscarMatriz(n).length);
    return { lista: Array.from(unicos.values()), faltan, tips };
  }

  /* ---------------- Botón en el resultado de la búsqueda por cargo ---------------- */
  document.addEventListener("matrices:resultado-cargo", ev => {
    if (!clave) return;
    const { acciones, sede, dep, cargo } = ev.detail;
    const b = document.createElement("button");
    b.className = "btn " + (esSel() ? "btn-azul" : "btn-verde"); b.textContent = esSel() ? "Generar constancia" : "Generar mi constancia";
    b.onclick = () => abrirConstancia(sede, dep, cargo);
    acciones.prepend(b);
  });

  function abrirConstancia(sede, dep, cargo){
    const m = matricesDelCargo(dep, cargo);
    const filas = m.lista.map(x => '<li><b>' + esc(x.d.nombre) + '</b> · ' + (x.rol === "principal" ? "matriz principal" : "también de su interés") + '</li>').join("");
    const caja = llenar("mConstancia", `
      <h2>${esSel() ? "Generar constancia" : "Generar mi constancia"}</h2>
      <p class="pie-txt">${esc(cargo[0])} · ${esc(dep[0])} · ${esc(sede || "")}</p>
      <div class="resumen-excel"><b>Tipología:</b> ${esc((m.tips || []).join(" · ") || "Por definir")}<br>
        <b>Matrices que incluye:</b>${m.lista.length ? '<ul class="lista-mat">' + filas + '</ul>' : ' ninguna'}</div>
      ${m.faltan.length ? '<div class="aviso-amarillo">No están en el buscador: ' + m.faltan.map(esc).join(", ") + '. No se incluirán.</div>' : ''}
      ${m.lista.length ? `
      <div class="campo"><label for="c_nombre">${esSel() ? "Nombre completo del trabajador" : "Su nombre completo"} *</label><input type="text" id="c_nombre" maxlength="120" autocomplete="off"></div>
      <div class="dos">
        <div class="campo"><label for="c_cedula">Cédula *</label><input type="text" id="c_cedula" maxlength="20" inputmode="numeric" autocomplete="off"></div>
        <div class="campo"><label for="c_ingreso">Fecha de ingreso *</label><input type="date" id="c_ingreso"></div>
      </div>
      <p class="nota-datos">Se abrirá el documento listo para imprimir o guardar en PDF. La constancia queda registrada con un número consecutivo.</p>`
      : '<div class="aviso-amarillo">Este cargo no tiene una matriz asignada en el buscador. ' + (esSel() ? 'Consulte con el equipo de SST.' : 'Comuníquese con Selección.') + '</div>'}
      <p class="error"></p>
      <div class="pie"><button class="btn btn-plano" data-cerrar>Cancelar</button>${m.lista.length ? '<button class="btn ${esSel() ? "btn-azul" : "btn-verde"}" id="c_generar">Generar constancia</button>' : ''}</div>`);
    if (!m.lista.length) return;
    setTimeout(() => $("#c_nombre").focus(), 60);
    $("#c_generar").onclick = () => generar(caja, sede, dep, cargo, m);
  }

  async function generar(caja, sede, dep, cargo, m){
    const nombre = $("#c_nombre").value.trim().replace(/\s+/g, " ");
    const cedula = $("#c_cedula").value.trim();
    const ingreso = $("#c_ingreso").value;
    if (nombre.length < 5) return error(caja, "Escriba el nombre completo del trabajador.");
    if (!/^[0-9.\- ]{5,20}$/.test(cedula)) return error(caja, "Escriba un número de cédula válido.");
    if (!ingreso) return error(caja, "Escriba la fecha de ingreso.");
    // La ventana se abre ya, dentro del clic, para que el navegador no la bloquee.
    const w = window.open("", "_blank");
    if (!w) return error(caja, "El navegador bloqueó la ventana nueva. Permita las ventanas emergentes para esta página.");
    w.document.write('<p style="font-family:Arial;padding:30px">Preparando la constancia…</p>');
    const btn = $("#c_generar"); btn.disabled = true; btn.textContent = "Generando…";
    try {
      const ids = m.lista.map(x => x.d.id);
      const { data, error: e } = await APP.sb.rpc("seleccion_contenido", { p_clave: clave, p_ids: ids });
      if (e) throw e;
      const porId = new Map((data || []).map(c => [c.matriz_id, c]));
      const sinExcel = m.lista.filter(x => !porId.has(x.d.id)).map(x => x.d.nombre);
      if (sinExcel.length) {
        w.close();
        return error(caja, "Falta cargar el Excel de: " + sinExcel.join(", ") + (esSel() ? ". Pida al equipo de SST que lo suba en el buscador." : ". Comuníquese con Selección."));
      }
      const matrices = m.lista.map(x => ({ rol: x.rol, d: x.d, c: porId.get(x.d.id) }));
      const datos = {
        nombre, cedula, fecha_ingreso: ingreso, sede: sede || "", departamento: dep[0], cargo: cargo[0],
        tipologias: (m.tips || []).join(" · "),
        matrices: matrices.map(x => ({ id: x.d.id, nombre: x.d.nombre, rol: x.rol, fecha: x.c.fecha, version: x.c.version, codigo: x.c.codigo }))
      };
      const reg = await APP.sb.rpc("seleccion_registrar", { p_clave: clave, p_datos: datos });
      if (reg.error) throw reg.error;
      escribirDocumento(w, Object.assign({ consecutivo: reg.data, emision: new Date() }, datos), matrices);
      APP.cerrar("#mConstancia");
      APP.aviso("Constancia " + reg.data + " generada");
    } catch (e) {
      console.error(e);
      try { w.close(); } catch (x) {}
      error(caja, "No se pudo generar la constancia: " + (e.message || "error desconocido"));
    } finally { btn.disabled = false; btn.textContent = "Generar constancia"; }
  }

  /* ---------------- Documento para imprimir ---------------- */
  const fechaLarga = f => {
    if (!f) return "—";
    const d = f instanceof Date ? f : new Date(String(f).slice(0, 10) + "T00:00:00");
    return isNaN(d) ? String(f) : d.toLocaleDateString("es-CO", { day: "numeric", month: "long", year: "numeric" });
  };
  const nivelColor = v => {
    const s = APP.clave(v);
    if (/muybajo|^aceptable/.test(s)) return "#bfe3c8";
    if (/^bajo/.test(s)) return "#dcefc2";
    if (/moderado|medio|alerta/.test(s)) return "#ffe58a";
    if (/muyalto|noaceptable|inaceptable/.test(s)) return "#f19a9a";
    if (/alto/.test(s)) return "#f6bd74";
    return "transparent";
  };
  const vacio = v => v == null || String(v).trim() === "" || /^n\/?a$/i.test(String(v).trim()) || String(v).trim() === "-";

  function tablaMatriz(c){
    const filas = c.filas || [];
    const constantes = ["proceso", "actividad", "tipo", "cargos"].filter(k => {
      const vals = new Set(filas.map(f => String(f[k] || "").trim()));
      return vals.size === 1 && !vacio([...vals][0]);
    });
    const etiquetas = { proceso: "Proceso", actividad: "Actividad / labor", tipo: "Tipo de actividad", cargos: "Cargos relacionados" };
    const variables = ["proceso", "actividad", "tipo", "cargos"].filter(k => !constantes.includes(k) && filas.some(f => !vacio(f[k])));
    const controles = [["elim", "Eliminación"], ["sust", "Sustitución"], ["ing", "Ingeniería"], ["adm", "Administrativos"], ["epp", "EPP"]];
    let html = "";
    if (constantes.length) {
      html += '<table class="ctx"><tr>' + constantes.map(k => '<td><small>' + etiquetas[k] + '</small>' + esc(filas[0][k]) + '</td>').join("") + '</tr></table>';
    }
    html += `<table class="mat">
      <colgroup><col style="width:3%"><col style="width:9%"><col style="width:19%"><col style="width:16%"><col style="width:17%"><col style="width:7.5%"><col style="width:3.5%"><col style="width:3.5%"><col style="width:7.5%"><col style="width:4.5%"><col style="width:9.5%"></colgroup>
      <thead><tr><th>N.º</th><th>Peligro</th><th>Riesgo asociado</th><th>Posible consecuencia</th><th>Generado por / fuente</th><th>Tiempo de exposición</th>
      <th title="Probabilidad">P</th><th title="Consecuencia">C</th><th>Nivel del riesgo bruto</th><th title="Vulnerabilidad">Vuln.</th><th>Nivel del riesgo residual</th></tr></thead>`;
    filas.forEach((f, i) => {
      const ctrl = controles.filter(([k]) => !vacio(f[k])).map(([k, l]) => '<b>' + l + ':</b> ' + esc(f[k])).join(" · ") || "Sin controles registrados";
      const extra = variables.map(k => '<b>' + etiquetas[k] + ':</b> ' + esc(f[k])).join(" · ");
      html += `<tbody class="peligro">
        ${extra ? '<tr class="sub"><td></td><td colspan="10">' + extra + '</td></tr>' : ''}
        <tr><td class="c">${esc(f.n || i + 1)}</td><td><b>${esc(f.peligro)}</b></td><td>${esc(f.riesgo)}</td><td>${esc(f.efectos)}</td><td>${esc(f.fuente)}</td>
        <td class="c">${esc(f.exposicion)}</td><td class="c">${esc(f.prob)}</td><td class="c">${esc(f.cons)}</td>
        <td class="c" style="background:${nivelColor(f.bruto)}"><b>${esc(f.bruto)}</b></td><td class="c">${esc(f.vuln)}</td>
        <td class="c" style="background:${nivelColor(f.residual)}"><b>${esc(f.residual)}</b></td></tr>
        <tr class="sub"><td></td><td colspan="5"><span class="et">Controles existentes</span>${ctrl}</td><td colspan="5"><span class="et">Recomendación</span>${esc(f.recom) || "—"}</td></tr>
      </tbody>`;
    });
    return html + "</table>";
  }

  function escribirDocumento(w, k, matrices){
    const logo = new URL("logo-uninorte.png", location.href).href;
    const titulo = "MATRIZ IPEVR Y CONSTANCIA DE SOCIALIZACIÓN";
    const secciones = matrices.map((x, i) => `
      <section class="matriz">
        <h2>${i + 2}. ${x.rol === "principal" ? "Matriz principal" : "Matriz de interés"} · ${esc(x.c.titulo || x.d.nombre)}</h2>
        <div class="meta"><span><b>Fecha:</b> ${esc(fechaLarga(x.c.fecha))}</span><span><b>Código:</b> ${esc(x.c.codigo || "—")}</span>
          <span><b>Versión:</b> ${esc(x.c.version || "—")}</span><span><b>Peligros identificados:</b> ${(x.c.filas || []).length}</span></div>
        ${tablaMatriz(x.c)}
      </section>`).join("");
    const nDecl = matrices.length + 2;
    const html = `<!doctype html><html lang="es"><head><meta charset="utf-8"><title>Constancia ${esc(k.consecutivo)} - ${esc(k.nombre)}</title>
<style>
@page { size: Letter landscape; margin: 11mm 10mm 13mm;
  @bottom-left { content: "${esc(k.consecutivo)} · Matriz IPEVR y constancia de socialización"; font: 7pt Arial; color: #666; }
  @bottom-right { content: "Página " counter(page) " de " counter(pages); font: 7pt Arial; color: #666; } }
* { box-sizing: border-box; }
body { font-family: Arial, Helvetica, sans-serif; color: #161616; font-size: 8.4pt; margin: 0; line-height: 1.3; }
.barra-imp { position: sticky; top: 0; background: #1f4f86; color: #fff; padding: 10px 16px; display: flex; gap: 14px; align-items: center; font-size: 10pt; z-index: 5; }
.barra-imp button { background: #ffcd00; border: 0; border-radius: 8px; padding: 8px 14px; font-weight: bold; cursor: pointer; font-size: 10pt; }
.hoja { padding: 14px; }
@media print { .barra-imp { display: none; } .hoja { padding: 0; } }
.cab { display: flex; border: 1.5px solid #161616; }
.cab .logo { width: 24%; display: flex; align-items: center; justify-content: center; padding: 8px; border-right: 1.5px solid #161616; }
.cab .logo img { max-width: 100%; max-height: 46px; }
.cab .tit { flex: 1; display: flex; flex-direction: column; justify-content: center; text-align: center; padding: 6px; }
.cab .tit b { font-size: 12pt; } .cab .tit span { font-size: 8pt; color: #555; margin-top: 2px; }
.cab .cod { width: 21%; border-left: 1.5px solid #161616; font-size: 7.6pt; }
.cab .cod div { padding: 3px 7px; border-bottom: 1px solid #161616; } .cab .cod div:last-child { border-bottom: 0; }
h2 { font-size: 9pt; text-transform: uppercase; letter-spacing: .4px; background: #CB333B; color: #fff; margin: 10px 0 0; padding: 5px 8px; break-after: avoid; }
table { border-collapse: collapse; width: 100%; }
.datos td { border: 1px solid #9a9a9a; padding: 4px 7px; font-size: 8.6pt; }
.datos td.e { background: #f2f0ee; font-weight: bold; width: 13%; font-size: 7.8pt; }
.meta { display: flex; gap: 22px; flex-wrap: wrap; border: 1px solid #9a9a9a; border-top: 0; padding: 4px 8px; font-size: 7.8pt; background: #faf9f8; }
.ctx td { border: 1px solid #9a9a9a; border-top: 0; padding: 4px 8px; vertical-align: top; font-size: 8pt; }
.ctx small { display: block; font-size: 6.6pt; text-transform: uppercase; color: #666; font-weight: bold; letter-spacing: .3px; }
.mat { margin-top: 6px; table-layout: fixed; }
.mat thead { display: table-header-group; }
.mat th { background: #3a3a3a; color: #fff; border: 1px solid #3a3a3a; padding: 4px 3px; font-size: 6.8pt; text-transform: uppercase; letter-spacing: .2px; line-height: 1.15; }
.mat td { border: 1px solid #b5b5b5; padding: 3px 4px; vertical-align: top; overflow-wrap: anywhere; }
.mat td.c { text-align: center; vertical-align: middle; }
.mat tbody.peligro { break-inside: avoid; page-break-inside: avoid; }
.mat tbody.peligro tr:first-child td { border-top: 1.6px solid #555; }
.mat tr.sub td { background: #f6f5f3; font-size: 7.8pt; }
.mat .et { display: block; font-size: 6.4pt; font-weight: bold; text-transform: uppercase; color: #CB333B; letter-spacing: .3px; margin-bottom: 1px; }
.leyenda { font-size: 7pt; color: #444; margin-top: 5px; line-height: 1.4; }
.final { break-inside: avoid; page-break-inside: avoid; }
.decl { border: 1px solid #9a9a9a; border-top: 0; padding: 9px 11px; line-height: 1.5; text-align: justify; font-size: 9pt; }
.firmas { display: flex; gap: 22px; margin-top: 30px; }
.firma { flex: 1; font-size: 8.4pt; }
.firma .linea { border-top: 1px solid #161616; padding-top: 3px; font-weight: bold; }
.firma .l { display: flex; gap: 6px; margin-top: 9px; } .firma .l span { flex: 1; border-bottom: 1px solid #777; }
.nota { font-size: 7pt; color: #555; margin-top: 10px; }
</style></head><body>
<div class="barra-imp"><button onclick="window.print()">Imprimir / Guardar PDF</button>
<span>En «Destino» elija <b>Guardar como PDF</b> para tener el archivo. Revise que la orientación sea <b>horizontal</b>.</span></div>
<div class="hoja">
<div class="cab">
  <div class="logo"><img src="${logo}" alt="Universidad del Norte"></div>
  <div class="tit"><b>${titulo}</b><span>Gestión Humana · Seguridad y Salud en el Trabajo</span></div>
  <div class="cod"><div><b>Código:</b> SST-FO-__</div><div><b>Versión:</b> 01</div><div><b>N.º:</b> ${esc(k.consecutivo)}</div><div><b>Emisión:</b> ${esc(fechaLarga(k.emision))}</div></div>
</div>
<h2>1. Datos del trabajador</h2>
<table class="datos">
  <tr><td class="e">Nombre completo</td><td>${esc(k.nombre)}</td><td class="e">Cédula</td><td>${esc(k.cedula)}</td><td class="e">Fecha de ingreso</td><td>${esc(fechaLarga(k.fecha_ingreso))}</td></tr>
  <tr><td class="e">Cargo</td><td>${esc(k.cargo)}</td><td class="e">Departamento</td><td>${esc(k.departamento)}</td><td class="e">Sede</td><td>${esc(k.sede)}</td></tr>
  <tr><td class="e">Tipología</td><td colspan="5">${esc(k.tipologias || "—")}</td></tr>
</table>
${secciones}
<p class="leyenda"><b>P:</b> probabilidad (1 muy baja a 5 muy alta) · <b>C:</b> consecuencia (1 insignificante a 5 catastrófica) ·
<b>Nivel del riesgo bruto</b> = P × C (muy bajo, bajo, moderado, alto, muy alto) · <b>Vuln.:</b> vulnerabilidad (1 muy baja a 5 muy alta) ·
<b>Nivel del riesgo residual</b> = vulnerabilidad × nivel del riesgo bruto convertido: aceptable, de alerta o no aceptable.</p>
<div class="final">
<h2>${nDecl}. Declaración del trabajador</h2>
<div class="decl">Yo, <b>${esc(k.nombre)}</b>, identificado(a) con cédula <b>${esc(k.cedula)}</b>, que ingreso al cargo de <b>${esc(k.cargo)}</b> en
<b>${esc(k.departamento)}</b>, declaro que recibí, leí y comprendí la Matriz de Identificación de Peligros, Evaluación y Valoración de Riesgos (IPEVR)
que corresponde a mi cargo, contenida en este documento; que conozco los peligros a los que puedo estar expuesto(a) en mis actividades, sus posibles
efectos y los controles definidos, y que me comprometo a cumplir las medidas de prevención y a reportar oportunamente cualquier condición insegura,
incidente o accidente al área de Seguridad y Salud en el Trabajo.</div>
<div class="firmas">
  <div class="firma" style="flex:0 0 42%"><div class="linea">Firma del trabajador</div><div class="l">Nombre:<span></span></div><div class="l">C.C.:<span></span></div><div class="l">Fecha:<span></span></div></div>
</div>
<p class="nota">Documento emitido en cumplimiento del Sistema de Gestión de Seguridad y Salud en el Trabajo (Decreto 1072 de 2015). Se archiva en la hoja de vida del trabajador.
Los datos personales se tratan conforme a la Ley 1581 de 2012 y solo se usan para este fin. Generado desde el buscador de matrices IPEVR.</p>
</div>
</div></body></html>`;
    w.document.open(); w.document.write(html); w.document.close();
  }
  APP._documentoConstancia = escribirDocumento;   // usado en pruebas

  /* ---------------- Historial de constancias ---------------- */
  async function abrirHistorial(){
    const caja = llenar("mHistorial", `<h2>Constancias generadas</h2><p class="pie-txt" id="histRes">Cargando…</p>
      <div class="tabla-scroll" id="histTabla"></div><p class="error"></p>
      <div class="pie"><button class="btn btn-plano" id="histCsv" disabled>Descargar Excel (CSV)</button><button class="btn btn-plano" data-cerrar>Cerrar</button></div>`, true);
    try {
      let filas;
      if (esSel()) { const r = await APP.sb.rpc("seleccion_historial", { p_clave: clave }); if (r.error) throw r.error; filas = r.data || []; }
      else if (!APP.edicion) throw new Error("No tiene acceso al historial");
      else { const r = await APP.sb.from("constancias").select("*").order("creado_en", { ascending: false }).limit(300); if (r.error) throw r.error; filas = r.data || []; }
      $("#histRes").textContent = filas.length ? filas.length + (filas.length === 1 ? " constancia registrada." : " constancias registradas (las 300 más recientes).") : "Todavía no se ha generado ninguna constancia.";
      const mats = f => (f.matrices || []).map(x => x.nombre + (x.version ? " " + x.version : "")).join(", ");
      $("#histTabla").innerHTML = '<table class="hist"><thead><tr><th>N.º</th><th>Fecha</th><th>Trabajador</th><th>Cédula</th><th>Cargo · Departamento</th><th>Matrices</th><th>Origen</th></tr></thead><tbody>' +
        filas.map(f => '<tr><td class="mono">' + esc(f.consecutivo) + '</td><td>' + esc(new Date(f.creado_en).toLocaleDateString("es-CO")) + '</td><td>' + esc(f.nombre) +
          '</td><td class="mono">' + esc(f.cedula) + '</td><td>' + esc(f.cargo) + '<br><span style="color:var(--suave)">' + esc(f.departamento) + '</span></td><td>' + esc(mats(f)) + '</td><td>' + esc(f.origen || "Selección") + '</td></tr>').join("") + '</tbody></table>';
      const b = $("#histCsv"); b.disabled = !filas.length;
      b.onclick = () => {
        const q = v => '"' + String(v == null ? "" : v).replace(/"/g, '""') + '"';
        const lineas = [["Consecutivo", "Fecha", "Trabajador", "Cédula", "Fecha de ingreso", "Sede", "Departamento", "Cargo", "Tipología", "Matrices", "Origen"].map(q).join(";")]
          .concat(filas.map(f => [f.consecutivo, new Date(f.creado_en).toLocaleString("es-CO"), f.nombre, f.cedula, f.fecha_ingreso, f.sede, f.departamento, f.cargo, f.tipologias, mats(f), f.origen || "Selección"].map(q).join(";")));
        const url = URL.createObjectURL(new Blob(["﻿" + lineas.join("\r\n")], { type: "text/csv;charset=utf-8" }));
        const a = document.createElement("a"); a.href = url; a.download = "constancias-ipevr.csv"; a.click();
        setTimeout(() => URL.revokeObjectURL(url), 2000);
      };
    } catch (e) {
      console.error(e);
      $("#histRes").textContent = "";
      error(caja, "No se pudo cargar el historial: " + (e.message || "error desconocido"));
    }
  }
  $("#btnHistSel").onclick = abrirHistorial;
  btnConst.onclick = abrirHistorial;

  /* ---------------- Excel de cada matriz (modo edición) ---------------- */
  let promesaXlsx = null;
  function cargarXlsx(){
    if (window.XLSX) return Promise.resolve(window.XLSX);
    if (!promesaXlsx) promesaXlsx = new Promise((ok, ko) => {
      const s = document.createElement("script");
      s.src = XLSX_URL; s.onload = () => ok(window.XLSX); s.onerror = () => { promesaXlsx = null; ko(new Error("No se pudo cargar el lector de Excel")); };
      document.head.appendChild(s);
    });
    return promesaXlsx;
  }

  const COLUMNAS = [
    ["n", /^(n|no|nro|numero|#)$/], ["proceso", /^proceso/], ["actividad", /^actividad/], ["tipo", /tipodeactividad|rutinaria/],
    ["cargos", /^cargo/], ["peligro", /^peligro$/], ["riesgo", /^riesgoasociado/], ["efectos", /posibleconsecuencia|efecto/],
    ["fuente", /generadopor|fuente/], ["exposicion", /tiempodeexposicion|exposicion/], ["prob", /^probabilidad/],
    ["cons", /^consecuencia/], ["bruto", /riesgobruto/], ["conversion", /^conversion/], ["elim", /^eliminacion/],
    ["sust", /^sustitucion/], ["ing", /ingenieria/], ["adm", /controlesadministrativos|^administrativ/], ["epp", /^epp|proteccionpersonal/],
    ["vuln", /^vulnerabilidad/], ["residual", /residual/], ["recom", /^recomendacion/]
  ];
  const norm = s => String(s == null ? "" : s).normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase().replace(/[^a-z0-9#]/g, "");

  function aIso(v){
    if (v instanceof Date && !isNaN(v)) return v.getFullYear() + "-" + String(v.getMonth() + 1).padStart(2, "0") + "-" + String(v.getDate()).padStart(2, "0");
    if (typeof v === "number" && window.XLSX) { const d = XLSX.SSF.parse_date_code(v); if (d) return d.y + "-" + String(d.m).padStart(2, "0") + "-" + String(d.d).padStart(2, "0"); }
    const m = String(v || "").match(/(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})/);
    if (m) return m[3] + "-" + m[2].padStart(2, "0") + "-" + m[1].padStart(2, "0");
    const m2 = String(v || "").match(/(\d{4})-(\d{2})-(\d{2})/);
    return m2 ? m2[0] : null;
  }

  // Lee un libro de Excel con el formato de matriz IPEVR de SST
  function leerMatriz(libro){
    let mejor = null;
    libro.SheetNames.forEach(nombre => {
      if (/instructivo|criterio|guia/i.test(norm(nombre))) return;
      const filas = XLSX.utils.sheet_to_json(libro.Sheets[nombre], { header: 1, raw: true, defval: null, blankrows: true });
      const h = filas.findIndex(r => r && r.some(c => norm(c) === "proceso") && r.some(c => /^peligro/.test(norm(c))));
      if (h < 0) return;
      const cab = filas[h], sub = filas[h + 1] || [];
      const ancho = Math.max(cab.length, sub.length);
      const columnas = []; let previa = "";
      for (let c = 0; c < ancho; c++) {
        if (cab[c] != null && String(cab[c]).trim()) previa = String(cab[c]).trim();
        const etiqueta = (sub[c] != null && String(sub[c]).trim()) ? String(sub[c]).trim() : (cab[c] != null ? String(cab[c]).trim() : "");
        if (!etiqueta) continue;
        const n = norm(etiqueta);
        const par = COLUMNAS.find(([, re]) => re.test(n));
        columnas.push({ c, clave: par ? par[0] : null, etiqueta, grupo: previa });
      }
      const conocidas = columnas.filter(x => x.clave);
      const datos = [];
      for (let r = h + 2; r < filas.length; r++) {
        const fila = filas[r] || [];
        const o = {}; let algo = false;
        conocidas.forEach(x => {
          let v = fila[x.c];
          if (v instanceof Date) v = aIso(v);
          v = v == null ? "" : String(v).replace(/\s+\n/g, "\n").trim();
          if (v && x.clave !== "n") algo = true;
          o[x.clave] = v;
        });
        if (algo && (o.peligro || o.riesgo)) datos.push(o);
      }
      // Encabezado: título, fecha, código y versión
      let titulo = "", fecha = null, codigo = "", version = "";
      for (let r = 0; r < h; r++) {
        const fila = filas[r] || [];
        fila.forEach((v, c) => {
          const n = norm(v);
          const siguiente = () => { for (let k = c + 1; k < fila.length; k++) { const s = fila[k]; if (s != null && String(s).trim() && !/^(fecha|codigo|version)$/.test(norm(s))) return s; if (s != null && /^(fecha|codigo|version)$/.test(norm(s))) return null; } return null; };
          if (!titulo && /matriz/.test(n) && n.length > 6) titulo = String(v).trim();
          if (n === "fecha") fecha = aIso(siguiente());
          if (n === "codigo") codigo = String(siguiente() || "").trim();
          if (n === "version") version = String(siguiente() || "").trim();
        });
      }
      const res = { hoja: nombre, titulo, fecha, codigo, version, filas: datos,
        columnas: columnas.map(x => ({ clave: x.clave, etiqueta: x.etiqueta })),
        desconocidas: columnas.filter(x => !x.clave).map(x => x.etiqueta) };
      if (!mejor || res.filas.length > mejor.filas.length) mejor = res;
    });
    return mejor;
  }
  APP._leerMatriz = leerMatriz;   // usado en pruebas

  async function cargarContenidos(){
    if (!APP.sb || !APP.edicion) { contenidos = null; return; }
    try {
      const { data, error: e } = await APP.sb.from("matriz_contenido").select("matriz_id,fecha,version,codigo,n_peligros,archivo_nombre,cargado_en");
      if (e) throw e;
      contenidos = {};
      (data || []).forEach(c => contenidos[c.matriz_id] = c);
    } catch (e) { console.warn("Tabla matriz_contenido no disponible:", e.message || e); contenidos = null; }
    APP.pintar();
  }

  document.addEventListener("matrices:carta", ev => {
    if (!APP.edicion || clave) return;
    const { acciones, matriz } = ev.detail;
    if (!matriz || !matriz.id || String(matriz.id).indexOf("base") === 0) return;
    const c = contenidos ? contenidos[matriz.id] : null;
    const chip = document.createElement("span");
    if (contenidos === null) { chip.className = "estado-excel no"; chip.textContent = "Excel: tabla no instalada"; }
    else if (!c) { chip.className = "estado-excel no"; chip.textContent = "Sin Excel cargado"; }
    else {
      const distinta = matriz.fecha_actualizacion && c.fecha && matriz.fecha_actualizacion !== c.fecha;
      chip.className = "estado-excel " + (distinta ? "no" : "ok");
      chip.textContent = distinta ? "Excel con otra fecha (" + c.fecha + ")" : "Excel cargado · " + (c.n_peligros || 0) + " peligros";
      chip.title = (c.archivo_nombre || "") + " · cargado el " + new Date(c.cargado_en).toLocaleString("es-CO");
    }
    const b = document.createElement("button");
    b.className = "btn btn-plano btn-xs"; b.textContent = c ? "Actualizar Excel" : "Subir Excel";
    b.onclick = () => elegirExcel(matriz);
    acciones.append(chip, b);
  });

  function elegirExcel(matriz){
    const inp = document.createElement("input");
    inp.type = "file"; inp.accept = ".xlsx,.xlsm,.xls";
    inp.onchange = () => { if (inp.files[0]) procesarExcel(matriz, inp.files[0]); };
    inp.click();
  }

  async function procesarExcel(matriz, archivo){
    const caja = llenar("mExcel", '<h2>Cargar Excel de la matriz</h2><p class="pie-txt">Leyendo «' + esc(archivo.name) + '»…</p><p class="error"></p><div class="pie"><button class="btn btn-plano" data-cerrar>Cerrar</button></div>');
    try {
      await cargarXlsx();
      const libro = XLSX.read(await archivo.arrayBuffer(), { type: "array", cellDates: true });
      const m = leerMatriz(libro);
      if (!m || !m.filas.length) return error(caja, "No encontré la tabla de la matriz en este archivo. Verifique que tenga las columnas PROCESO y PELIGRO.");
      const faltan = ["peligro", "riesgo", "efectos", "bruto", "residual", "recom"].filter(k => !m.columnas.some(c => c.clave === k));
      const distinta = matriz.fecha_actualizacion && m.fecha && matriz.fecha_actualizacion !== m.fecha;
      llenar("mExcel", `
        <h2>Cargar Excel de la matriz</h2>
        <p class="pie-txt">Revise que los datos correspondan a la matriz <b>${esc(matriz.nombre)}</b> antes de guardar.</p>
        <div class="resumen-excel">
          <div><b>Archivo:</b> ${esc(archivo.name)}</div><div><b>Hoja leída:</b> ${esc(m.hoja)}</div>
          <div><b>Título:</b> ${esc(m.titulo || "—")}</div><div><b>Fecha:</b> ${esc(fechaLarga(m.fecha))}</div>
          <div><b>Código:</b> ${esc(m.codigo || "—")}</div><div><b>Versión:</b> ${esc(m.version || "—")}</div>
          <div><b>Peligros:</b> ${m.filas.length}</div>
        </div>
        ${distinta ? '<div class="aviso-amarillo">La fecha del Excel (' + esc(fechaLarga(m.fecha)) + ') no coincide con la fecha de actualización registrada en la ficha (' + esc(fechaLarga(matriz.fecha_actualizacion)) + '). Si la matriz cambió, actualice también la fecha en «Editar».</div>' : ''}
        ${faltan.length ? '<div class="aviso-amarillo">No encontré estas columnas: ' + faltan.join(", ") + '. Saldrán vacías en la constancia.</div>' : ''}
        ${m.desconocidas.length ? '<div class="aviso-amarillo">Columnas que no se incluirán: ' + m.desconocidas.map(esc).join(", ") + '.</div>' : ''}
        <p class="error"></p>
        <div class="pie"><button class="btn btn-plano" data-cerrar>Cancelar</button><button class="btn btn-rojo" id="guardarExcel">Guardar en el buscador</button></div>`);
      const cajaB = $("#mExcel .caja-modal");
      $("#guardarExcel").onclick = async () => {
        const b = $("#guardarExcel"); b.disabled = true; b.textContent = "Guardando…";
        try {
          const { error: e } = await APP.sb.from("matriz_contenido").upsert({
            matriz_id: matriz.id, titulo: m.titulo || null, fecha: m.fecha || null, codigo: m.codigo || null, version: m.version || null,
            hoja: m.hoja, archivo_nombre: archivo.name, columnas: m.columnas, filas: m.filas, n_peligros: m.filas.length,
            cargado_en: new Date().toISOString()
          }, { onConflict: "matriz_id" });
          if (e) throw e;
          APP.cerrar("#mExcel");
          APP.aviso("Excel de «" + matriz.nombre + "» guardado: " + m.filas.length + " peligros");
          cargarContenidos();
        } catch (e) {
          console.error(e);
          error(cajaB, "No se pudo guardar: " + (e.message || "error desconocido"));
          b.disabled = false; b.textContent = "Guardar en el buscador";
        }
      };
    } catch (e) {
      console.error(e);
      error(caja, "No se pudo leer el archivo: " + (e.message || "error desconocido"));
    }
  }

  /* ---------------- Cambios de modo edición ---------------- */
  let edicionPrevia = null;
  setInterval(() => {
    if (APP.edicion !== edicionPrevia) {
      edicionPrevia = APP.edicion;
      pintarBarra();
      if (APP.edicion) cargarContenidos(); else contenidos = null;
    }
  }, 700);

  /* ---------------- Arranque ---------------- */
  const guardada = leer();
  if (guardada && guardada.clave && APP.sb) {
    APP.sb.rpc("acceso_rol", { p_clave: guardada.clave }).then(({ data }) => {
      if (data && data === guardada.rol) { clave = guardada.clave; rol = data; pintarBarra(); APP.pintarCargo(); } else guardar(null);
    });
  }
  pintarBarra();
})();
